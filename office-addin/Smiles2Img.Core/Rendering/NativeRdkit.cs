using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

namespace Smiles2Img.Rendering;

/// <summary>
/// Managed P/Invoke bridge to the LLVM Clang-compiled static RDKit C-ABI library
/// (<c>smiles2img_rdkit.dll</c>, Release 2026.09.3 + IUPAC InChI 1.07.3).
/// Provides thread-safe physicochemical descriptors, SMARTS matching, canonical SMILES,
/// and Standard InChI/InChIKey generation with zero external CRT/Boost dependencies.
/// </summary>
public static class NativeRdkit
{
    internal const int FormatSmiles = 0;
    internal const int FormatInchi = 1;
    internal const int FormatMolBlock = 2;

    private const int StatusOk = 0;
    private const int StatusBufferTooSmall = -3;
    private const int MaxPooledScratchBytes = 65536;

    private const string DllName = "smiles2img_rdkit.dll";

    private static readonly object InitLock = new();
    private static volatile bool _initialized;
    private static volatile string? _rdkitVersion;
    private static volatile string? _inchiVersion;
    private static volatile bool _legacyInchiBridge;

    // Reusable per-thread scratch buffers avoid heap churn on hot Excel UDF loops while capping retention at 64 KB.
    [ThreadStatic] private static byte[]? _inputScratch;
    [ThreadStatic] private static byte[]? _queryScratch;
    [ThreadStatic] private static byte[]? _formulaScratch;
    [ThreadStatic] private static byte[]? _outputScratch;
    [ThreadStatic] private static byte[]? _inchiKeyScratch;

    [StructLayout(LayoutKind.Sequential)]
    internal struct S2iRdkitAnalysis
    {
        public double MolecularWeight;
        public double ExactMass;
        public double LogP;
        public double Tpsa;
        public double TpsaWithSP;
        public double Fsp3;
        public int HeavyAtomCount;
        public int RingCount;
        public int AromaticRingCount;
        public int HasLogP;
        public int HasTpsa;
        public int HasTpsaWithSP;
        public int HasQueryOrDummyAtoms;
        public int HasTransitionMetal;
        public int AtomCount;
        public int Reserved;
    }

    public static string RdkitVersion
    {
        get
        {
            if (_rdkitVersion != null) return _rdkitVersion;
            EnsureInitialized();
            var ptr = s2i_rdkit_version();
            var ver = ptr != IntPtr.Zero ? (Marshal.PtrToStringAnsi(ptr) ?? "unknown") : "unknown";
            _rdkitVersion = ver;
            return ver;
        }
    }

    public static string InchiVersion
    {
        get
        {
            if (_inchiVersion != null) return _inchiVersion;
            EnsureInitialized();
            var ptr = s2i_rdkit_inchi_version();
            var ver = ptr != IntPtr.Zero ? (Marshal.PtrToStringAnsi(ptr) ?? "unknown") : "unknown";
            _inchiVersion = ver;
            return ver;
        }
    }

    public static void EnsureInitialized(string? fallbackDirectory = null)
    {
        if (_initialized) return;
        lock (InitLock)
        {
            if (_initialized) return;

            NativeIndigo.EnsureInitialized(fallbackDirectory);

            if (NativeLibraryLoader.IsModuleLoaded(DllName))
            {
                _initialized = true;
                return;
            }

            var nativeDir = NativeIndigo.NativeDirectory;
            if (!string.IsNullOrEmpty(nativeDir))
            {
                var dllPath = Path.Combine(nativeDir!, DllName);
                if (File.Exists(dllPath))
                {
                    NativeLibraryLoader.LoadLibraryOrThrow(dllPath, "Cannot load RDKit native library: ");
                    _initialized = true;
                    return;
                }
            }

            // Fallback probe next to base directory or extracted embedded bundle cache.
            var probeDir = !string.IsNullOrEmpty(fallbackDirectory)
                ? fallbackDirectory!
                : AppDomain.CurrentDomain.BaseDirectory;
            var fallbackPath = Path.Combine(probeDir, DllName);
            if (!File.Exists(fallbackPath))
            {
                var bundleDir = NativeIndigo.GetOrExtractCachedBundleDirectory();
                fallbackPath = Path.Combine(bundleDir, DllName);
            }

            if (File.Exists(fallbackPath))
            {
                NativeLibraryLoader.LoadLibraryOrThrow(fallbackPath, "Cannot load RDKit native library: ");
                _initialized = true;
                return;
            }

            throw new DllNotFoundException($"Cannot locate {DllName} in '{nativeDir ?? probeDir}'.");
        }
    }

    internal static bool Validate(string? input, int format)
    {
        if (string.IsNullOrWhiteSpace(input)) return false;
        EnsureInitialized();
        var bytes = ToUtf8Z(input!, ref _inputScratch);
        return s2i_rdkit_validate(bytes, format) == StatusOk;
    }

    internal static bool TryAnalyze(
        string? input,
        int format,
        out S2iRdkitAnalysis analysis,
        out string formula,
        out string canonicalSmiles)
    {
        analysis = default;
        formula = "";
        canonicalSmiles = "";
        if (string.IsNullOrWhiteSpace(input)) return false;

        EnsureInitialized();
        var inputBytes = ToUtf8Z(input!, ref _inputScratch);
        var formulaBuf = RentScratch(ref _formulaScratch, 256);
        var smilesBuf = RentScratch(ref _outputScratch, Math.Max(1024, input!.Length * 2 + 64));

        var rc = s2i_rdkit_analyze(
            inputBytes,
            format,
            out analysis,
            formulaBuf,
            formulaBuf.Length,
            out var reqFormulaLen,
            smilesBuf,
            smilesBuf.Length,
            out var reqSmilesLen);

        if (rc == StatusBufferTooSmall)
        {
            if (reqFormulaLen > formulaBuf.Length)
                formulaBuf = RentScratch(ref _formulaScratch, reqFormulaLen);
            if (reqSmilesLen > smilesBuf.Length)
                smilesBuf = RentScratch(ref _outputScratch, reqSmilesLen);

            rc = s2i_rdkit_analyze(
                inputBytes,
                format,
                out analysis,
                formulaBuf,
                formulaBuf.Length,
                out _,
                smilesBuf,
                smilesBuf.Length,
                out _);
        }

        if (rc != StatusOk)
            return false;

        formula = FromUtf8Z(formulaBuf);
        canonicalSmiles = FromUtf8Z(smilesBuf);
        return true;
    }

    internal static string? TryToSmiles(string? input, int format)
    {
        if (string.IsNullOrWhiteSpace(input)) return null;
        EnsureInitialized();
        var inputBytes = ToUtf8Z(input!, ref _inputScratch);
        return InvokeStringCall(
            (buf, len, out req) => s2i_rdkit_to_smiles(inputBytes, format, buf, len, out req),
            initialSize: Math.Max(512, input!.Length * 2 + 64));
    }

    internal static string? TryToInchi(string? input, int format)
    {
        if (string.IsNullOrWhiteSpace(input)) return null;
        EnsureInitialized();
        var inputBytes = ToUtf8Z(input!, ref _inputScratch);
        return InvokeStringCall(
            (buf, len, out req) => s2i_rdkit_to_inchi(inputBytes, format, buf, len, out req),
            initialSize: Math.Max(1024, input!.Length * 2 + 128));
    }

    internal static (string? Inchi, string? Key) TryToInchiAndKey(string? input, int format)
    {
        if (string.IsNullOrWhiteSpace(input)) return (null, null);
        EnsureInitialized();

        if (!_legacyInchiBridge)
        {
            try
            {
                var source = ToUtf8Z(input!, ref _inputScratch);
                var inchi = RentScratch(ref _outputScratch, Math.Max(1024, input!.Length * 2 + 128));
                var key = RentScratch(ref _inchiKeyScratch, 28);
                var status = s2i_rdkit_to_inchi_and_key(source, format, inchi, inchi.Length,
                    out var inchiRequired, key, key.Length, out var keyRequired);
                if (status == StatusBufferTooSmall && (inchiRequired > inchi.Length || keyRequired > key.Length))
                {
                    inchi = RentScratch(ref _outputScratch, inchiRequired);
                    key = RentScratch(ref _inchiKeyScratch, keyRequired);
                    status = s2i_rdkit_to_inchi_and_key(source, format, inchi, inchi.Length,
                        out _, key, key.Length, out _);
                }
                if (status == StatusOk)
                    return (FromUtf8Z(inchi), FromUtf8Z(key));
            }
            catch (EntryPointNotFoundException)
            {
                // An already loaded native DLL can predate the combined entry point.
                _legacyInchiBridge = true;
            }
        }

        var legacyInchi = TryToInchi(input, format);
        return (legacyInchi, TryInchiToInchiKey(legacyInchi));
    }

    internal static string? TryInchiToInchiKey(string? inchi)
    {
        if (string.IsNullOrWhiteSpace(inchi)) return null;
        EnsureInitialized();
        var inputBytes = ToUtf8Z(inchi!, ref _inputScratch);
        return InvokeStringCall(
            (buf, len, out req) => s2i_rdkit_inchi_to_inchikey(inputBytes, buf, len, out req),
            initialSize: 64);
    }

    internal static string? TryToInchiKey(string? input, int format)
    {
        if (string.IsNullOrWhiteSpace(input)) return null;
        EnsureInitialized();
        var inputBytes = ToUtf8Z(input!, ref _inputScratch);
        return InvokeStringCall(
            (buf, len, out req) => s2i_rdkit_to_inchikey(inputBytes, format, buf, len, out req),
            initialSize: 64);
    }

    internal static bool? TrySubstructMatch(
        string? target,
        int targetFormat,
        string? smartsQuery,
        bool useChirality = true)
    {
        if (string.IsNullOrWhiteSpace(target) || string.IsNullOrWhiteSpace(smartsQuery))
            return null;

        EnsureInitialized();
        var targetBytes = ToUtf8Z(target!, ref _inputScratch);
        var queryBytes = ToUtf8Z(smartsQuery!, ref _queryScratch);
        var rc = s2i_rdkit_substruct_match(
            targetBytes,
            targetFormat,
            queryBytes,
            useChirality ? 1 : 0,
            out var matched);

        return rc == StatusOk ? matched != 0 : null;
    }

    private delegate int NativeStringInvoker(byte[] buffer, int bufferLength, out int requiredLength);

    private static string? InvokeStringCall(NativeStringInvoker invoker, int initialSize)
    {
        var buf = RentScratch(ref _outputScratch, initialSize);
        var rc = invoker(buf, buf.Length, out var required);
        if (rc == StatusBufferTooSmall && required > buf.Length)
        {
            buf = RentScratch(ref _outputScratch, required);
            rc = invoker(buf, buf.Length, out _);
        }
        return rc == StatusOk ? FromUtf8Z(buf) : null;
    }

    private static byte[] RentScratch(ref byte[]? slot, int minSize)
    {
        var buf = slot;
        if (buf != null && buf.Length >= minSize)
            return buf;

        int allocSize = Math.Max(minSize, 256);
        buf = new byte[allocSize];
        if (allocSize <= MaxPooledScratchBytes)
            slot = buf;
        return buf;
    }

    private static byte[] ToUtf8Z(string text, ref byte[]? scratchSlot)
    {
        var byteCount = Encoding.UTF8.GetByteCount(text);
        var buf = RentScratch(ref scratchSlot, byteCount + 1);
        Encoding.UTF8.GetBytes(text, 0, text.Length, buf, 0);
        buf[byteCount] = 0;
        return buf;
    }

    private static string FromUtf8Z(byte[] buf)
    {
        var len = Array.IndexOf(buf, (byte)0);
        if (len < 0) len = buf.Length;
        return len == 0 ? "" : Encoding.UTF8.GetString(buf, 0, len);
    }

    [DllImport(DllName, EntryPoint = "s2i_rdkit_version", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr s2i_rdkit_version();

    [DllImport(DllName, EntryPoint = "s2i_rdkit_inchi_version", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr s2i_rdkit_inchi_version();

    [DllImport(DllName, EntryPoint = "s2i_rdkit_validate", CallingConvention = CallingConvention.Cdecl)]
    private static extern int s2i_rdkit_validate(byte[] input, int inputFormat);

    [DllImport(DllName, EntryPoint = "s2i_rdkit_analyze", CallingConvention = CallingConvention.Cdecl)]
    private static extern int s2i_rdkit_analyze(
        byte[] input,
        int inputFormat,
        out S2iRdkitAnalysis outAnalysis,
        byte[] formulaBuf,
        int formulaBufLen,
        out int outFormulaLen,
        byte[] smilesBuf,
        int smilesBufLen,
        out int outSmilesLen);

    [DllImport(DllName, EntryPoint = "s2i_rdkit_to_smiles", CallingConvention = CallingConvention.Cdecl)]
    private static extern int s2i_rdkit_to_smiles(
        byte[] input,
        int inputFormat,
        byte[] outBuf,
        int outBufLen,
        out int outRequiredLen);

    [DllImport(DllName, EntryPoint = "s2i_rdkit_to_inchi", CallingConvention = CallingConvention.Cdecl)]
    private static extern int s2i_rdkit_to_inchi(
        byte[] input,
        int inputFormat,
        byte[] outBuf,
        int outBufLen,
        out int outRequiredLen);

    [DllImport(DllName, EntryPoint = "s2i_rdkit_to_inchi_and_key", CallingConvention = CallingConvention.Cdecl)]
    private static extern int s2i_rdkit_to_inchi_and_key(byte[] input, int inputFormat,
        byte[] inchi, int inchiLength, out int inchiRequired, byte[] key, int keyLength, out int keyRequired);

    [DllImport(DllName, EntryPoint = "s2i_rdkit_inchi_to_inchikey", CallingConvention = CallingConvention.Cdecl)]
    private static extern int s2i_rdkit_inchi_to_inchikey(
        byte[] inchi,
        byte[] outBuf,
        int outBufLen,
        out int outRequiredLen);

    [DllImport(DllName, EntryPoint = "s2i_rdkit_to_inchikey", CallingConvention = CallingConvention.Cdecl)]
    private static extern int s2i_rdkit_to_inchikey(
        byte[] input,
        int inputFormat,
        byte[] outBuf,
        int outBufLen,
        out int outRequiredLen);

    [DllImport(DllName, EntryPoint = "s2i_rdkit_substruct_match", CallingConvention = CallingConvention.Cdecl)]
    private static extern int s2i_rdkit_substruct_match(
        byte[] targetInput,
        int targetFormat,
        byte[] smartsQuery,
        int useChirality,
        out int outMatched);
}
