using System;
using System.ComponentModel;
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

    private const uint LoadWithAlteredSearchPath = 0x00000008;
    private const uint SearchDllDirectory = 0x00000100;
    private const uint SearchDefaultDirectories = 0x00001000;

    private const string DllName = "smiles2img_rdkit.dll";

    private static readonly object InitLock = new();
    private static volatile bool _initialized;
    private static volatile string? _rdkitVersion;
    private static volatile string? _inchiVersion;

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

            var nativeDir = NativeIndigo.NativeDirectory;
            if (!string.IsNullOrEmpty(nativeDir))
            {
                var dllPath = Path.Combine(nativeDir!, DllName);
                if (File.Exists(dllPath))
                {
                    if (LoadLibraryEx(dllPath, IntPtr.Zero, LoadWithAlteredSearchPath) == IntPtr.Zero &&
                        LoadLibraryEx(dllPath, IntPtr.Zero, SearchDllDirectory | SearchDefaultDirectories) == IntPtr.Zero &&
                        LoadLibrary(dllPath) == IntPtr.Zero)
                    {
                        var error = Marshal.GetLastWin32Error();
                        throw new Win32Exception(error, "Cannot load RDKit native library: " + dllPath);
                    }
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
                if (LoadLibraryEx(fallbackPath, IntPtr.Zero, LoadWithAlteredSearchPath) == IntPtr.Zero &&
                    LoadLibraryEx(fallbackPath, IntPtr.Zero, SearchDllDirectory | SearchDefaultDirectories) == IntPtr.Zero &&
                    LoadLibrary(fallbackPath) == IntPtr.Zero)
                {
                    var error = Marshal.GetLastWin32Error();
                    throw new Win32Exception(error, "Cannot load RDKit native library: " + fallbackPath);
                }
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
        var bytes = ToUtf8Z(input!);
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
        var inputBytes = ToUtf8Z(input!);
        var formulaBuf = new byte[256];
        var smilesBuf = new byte[Math.Max(1024, input!.Length * 2 + 64)];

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
                formulaBuf = new byte[reqFormulaLen];
            if (reqSmilesLen > smilesBuf.Length)
                smilesBuf = new byte[reqSmilesLen];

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
        var inputBytes = ToUtf8Z(input!);
        return InvokeStringCall(
            (buf, len, out req) => s2i_rdkit_to_smiles(inputBytes, format, buf, len, out req),
            initialSize: Math.Max(512, input!.Length * 2 + 64));
    }

    internal static string? TryToInchi(string? input, int format)
    {
        if (string.IsNullOrWhiteSpace(input)) return null;
        EnsureInitialized();
        var inputBytes = ToUtf8Z(input!);
        return InvokeStringCall(
            (buf, len, out req) => s2i_rdkit_to_inchi(inputBytes, format, buf, len, out req),
            initialSize: Math.Max(1024, input!.Length * 2 + 128));
    }

    internal static string? TryInchiToInchiKey(string? inchi)
    {
        if (string.IsNullOrWhiteSpace(inchi)) return null;
        EnsureInitialized();
        var inputBytes = ToUtf8Z(inchi!);
        return InvokeStringCall(
            (buf, len, out req) => s2i_rdkit_inchi_to_inchikey(inputBytes, buf, len, out req),
            initialSize: 64);
    }

    internal static string? TryToInchiKey(string? input, int format)
    {
        if (string.IsNullOrWhiteSpace(input)) return null;
        EnsureInitialized();
        var inputBytes = ToUtf8Z(input!);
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
        var targetBytes = ToUtf8Z(target!);
        var queryBytes = ToUtf8Z(smartsQuery!);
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
        var buf = new byte[initialSize];
        var rc = invoker(buf, buf.Length, out var required);
        if (rc == StatusBufferTooSmall && required > buf.Length)
        {
            buf = new byte[required];
            rc = invoker(buf, buf.Length, out _);
        }
        return rc == StatusOk ? FromUtf8Z(buf) : null;
    }

    private static byte[] ToUtf8Z(string text)
    {
        var byteCount = Encoding.UTF8.GetByteCount(text);
        var buf = new byte[byteCount + 1];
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

    [DllImport("kernel32.dll", EntryPoint = "LoadLibraryExW", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr LoadLibraryEx(string fileName, IntPtr file, uint flags);

    [DllImport("kernel32.dll", EntryPoint = "LoadLibraryW", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr LoadLibrary(string fileName);
}
