using System;
using System.ComponentModel;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;

namespace Smiles2Img.Rendering;

public static class NativeIndigo
{
    private const uint LoadWithAlteredSearchPath = 0x00000008;
    private const uint SearchDllDirectory = 0x00000100;
    private const uint SearchDefaultDirectories = 0x00001000;

    private static volatile string? _nativeDirectory;
    public static string? NativeDirectory => _nativeDirectory;

    private static readonly object initLock = new();

    public static void EnsureInitialized(string? fallbackDirectory = null)
    {
        if (!string.IsNullOrEmpty(_nativeDirectory)) return;
        lock (initLock)
        {
            if (!string.IsNullOrEmpty(_nativeDirectory)) return;
            var dir = fallbackDirectory;
            if (string.IsNullOrEmpty(dir))
            {
                try { dir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location); } catch { }
            }
            Initialize(dir ?? "");
        }
    }

    public static void Initialize(string fallbackDirectory)
    {
        if (!string.IsNullOrEmpty(_nativeDirectory)) return;
        lock (initLock)
        {
            if (!string.IsNullOrEmpty(_nativeDirectory)) return;
            var targetDir = GetOrExtractNativeDirectory(fallbackDirectory);

            var dllsToLoad = Environment.Is64BitProcess
                ? new[] { "vcruntime140.dll", "vcruntime140_1.dll", "msvcp140.dll", "indigo.dll", "indigo-renderer.dll", "indigo-inchi.dll", "smiles2img_rdkit.dll" }
                : new[] { "vcruntime140.dll", "msvcp140.dll", "indigo.dll", "indigo-renderer.dll", "indigo-inchi.dll", "smiles2img_rdkit.dll" };

            foreach (var name in dllsToLoad)
            {
                // Avoid loading a second copy of MSVC CRT DLLs when the host (e.g. Office16\)
                // has already loaded them into the process (prevents OFFICE_MODULE_VERSION_MISMATCH).
                if (ShouldSkipPreloadCrt(name))
                    continue;

                var path = Path.Combine(targetDir, name);
                if (!File.Exists(path)) continue;

                if (LoadLibraryEx(path, IntPtr.Zero, LoadWithAlteredSearchPath) == IntPtr.Zero &&
                    LoadLibraryEx(path, IntPtr.Zero, SearchDllDirectory | SearchDefaultDirectories) == IntPtr.Zero &&
                    LoadLibrary(path) == IntPtr.Zero)
                {
                    var error = Marshal.GetLastWin32Error();
                    if (name.StartsWith("indigo", StringComparison.OrdinalIgnoreCase) ||
                        name.Equals("smiles2img_rdkit.dll", StringComparison.OrdinalIgnoreCase))
                        throw new Win32Exception(error, "Cannot load native cheminformatics library: " + path);
                }
            }

            ConfigureWebView2Loader(targetDir);
            _nativeDirectory = targetDir;
        }
    }

    internal static bool IsHostSharedCrtDll(string dllName)
        => string.Equals(dllName, "vcruntime140.dll", StringComparison.OrdinalIgnoreCase) ||
           string.Equals(dllName, "vcruntime140_1.dll", StringComparison.OrdinalIgnoreCase) ||
           string.Equals(dllName, "msvcp140.dll", StringComparison.OrdinalIgnoreCase);

    internal static bool ShouldSkipPreloadCrt(string dllName, Func<string, IntPtr>? moduleLookup = null)
    {
        if (!IsHostSharedCrtDll(dllName))
            return false;

        var lookup = moduleLookup ?? GetModuleHandle;
        return lookup(dllName) != IntPtr.Zero;
    }

    internal static bool ShouldSetWebView2LoaderFolder(Func<string, IntPtr>? moduleLookup = null)
    {
        var lookup = moduleLookup ?? GetModuleHandle;
        return lookup("WebView2Loader.dll") == IntPtr.Zero;
    }

    internal static string ResolvePreferredWebView2LoaderDirectory(string bundleDirectory, string? hostProcessPath = null)
    {
        try
        {
            var exePath = hostProcessPath;
            if (string.IsNullOrEmpty(exePath))
                exePath = System.Diagnostics.Process.GetCurrentProcess().MainModule?.FileName;

            var hostDir = !string.IsNullOrEmpty(exePath) ? Path.GetDirectoryName(exePath) : null;
            if (!string.IsNullOrEmpty(hostDir) && File.Exists(Path.Combine(hostDir!, "WebView2Loader.dll")))
                return hostDir!;
        }
        catch { }

        return bundleDirectory;
    }

    public static void EnsureWebView2Loader()
    {
        if (!ShouldSetWebView2LoaderFolder())
        {
            ConfigureWebView2Loader("");
            return;
        }

        var dir = _nativeDirectory;
        if (string.IsNullOrEmpty(dir))
        {
            var hostPreferred = ResolvePreferredWebView2LoaderDirectory("");
            if (!string.IsNullOrEmpty(hostPreferred))
            {
                ConfigureWebView2Loader(hostPreferred);
                return;
            }
            dir = GetOrExtractCachedBundleDirectory();
        }

        if (!string.IsNullOrEmpty(dir))
            ConfigureWebView2Loader(dir!);
    }

    private static void ConfigureWebView2Loader(string directory)
    {
        try
        {
            if (ShouldSetWebView2LoaderFolder())
            {
                var preferredDir = ResolvePreferredWebView2LoaderDirectory(directory);
                if (!string.IsNullOrEmpty(preferredDir))
                    Microsoft.Web.WebView2.Core.CoreWebView2Environment.SetLoaderDllFolderPath(preferredDir);
            }
            else
            {
                // Host already loaded WebView2Loader.dll (e.g. Office16\WebView2Loader.dll);
                // clear any custom folder path so CoreWebView2Environment reuses the in-process module.
                Microsoft.Web.WebView2.Core.CoreWebView2Environment.SetLoaderDllFolderPath("");
            }
        }
        catch { }
    }

    private static string GetOrExtractNativeDirectory(string fallbackDirectory)
    {
        if (!string.IsNullOrEmpty(fallbackDirectory) &&
            File.Exists(Path.Combine(fallbackDirectory, "indigo.dll")) &&
            File.Exists(Path.Combine(fallbackDirectory, "indigo-renderer.dll")))
        {
            return fallbackDirectory;
        }

        if (!string.IsNullOrEmpty(fallbackDirectory))
        {
            var suiteDir = Path.Combine(fallbackDirectory, "Smiles2Img");
            if (File.Exists(Path.Combine(suiteDir, "indigo.dll")) &&
                File.Exists(Path.Combine(suiteDir, "indigo-renderer.dll")))
            {
                return suiteDir;
            }
        }

        return GetOrExtractCachedBundleDirectory();
    }

    internal static string GetOrExtractCachedBundleDirectory()
    {
        var bitness = Environment.Is64BitProcess ? "x64" : "x86";
        var assembly = typeof(NativeIndigo).Assembly;
        var prefix = "Smiles2Img.Native." + bitness + ".";
        var versionTag = ComputeNativeVersionTag(assembly, prefix);

        var cacheDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "Smiles2Img", "native", versionTag, bitness);

        var markerFile = Path.Combine(cacheDir, ".ready");
        if (File.Exists(markerFile) &&
            File.Exists(Path.Combine(cacheDir, "indigo.dll")) &&
            File.Exists(Path.Combine(cacheDir, "indigo-renderer.dll")) &&
            File.Exists(Path.Combine(cacheDir, "indigo-inchi.dll")) &&
            File.Exists(Path.Combine(cacheDir, "smiles2img_rdkit.dll")))
        {
            return cacheDir;
        }

        Directory.CreateDirectory(cacheDir);

        foreach (var resourceName in assembly.GetManifestResourceNames())
        {
            if (!resourceName.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) continue;

            var fileName = resourceName.Substring(prefix.Length);
            var destPath = Path.Combine(cacheDir, fileName);

            using var stream = assembly.GetManifestResourceStream(resourceName);
            if (stream == null) continue;

            if (!File.Exists(destPath) || new FileInfo(destPath).Length != stream.Length)
            {
                var tempPath = destPath + "." + Guid.NewGuid().ToString("N") + ".tmp";
                try
                {
                    using (var fileStream = new FileStream(tempPath, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                        stream.CopyTo(fileStream);

                    try
                    {
                        File.Move(tempPath, destPath);
                    }
                    catch (IOException)
                    {
                        // Another Office host extracted the identical versioned file concurrently.
                    }
                }
                catch (IOException) { }
                finally
                {
                    try { if (File.Exists(tempPath)) File.Delete(tempPath); } catch { }
                }
            }
        }

        try { File.WriteAllText(markerFile, versionTag); } catch { }
        return cacheDir;
    }

    private static string ComputeNativeVersionTag(Assembly assembly, string prefix)
    {
        var ver = assembly.GetName().Version?.ToString() ?? "0.0.0.0";
        var sb = new StringBuilder(ver);
        var names = assembly.GetManifestResourceNames();
        Array.Sort(names, StringComparer.OrdinalIgnoreCase);
        foreach (var name in names)
        {
            if (!name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) continue;
            using var s = assembly.GetManifestResourceStream(name);
            sb.Append('|').Append(name).Append('=').Append(s?.Length ?? 0);
        }
        using var sha = SHA256.Create();
        var hash = sha.ComputeHash(Encoding.UTF8.GetBytes(sb.ToString()));
        var hex = new StringBuilder(8);
        for (int i = 0; i < 4; i++) hex.Append(hash[i].ToString("x2"));
        return $"{ver}-{hex}";
    }

    [DllImport("indigo.dll", EntryPoint = "indigoGetLastError", CallingConvention = CallingConvention.Cdecl)]
    private static extern IntPtr IndigoGetLastError();

    internal static string GetLastIndigoError()
    {
        var ptr = IndigoGetLastError();
        return ptr == IntPtr.Zero ? "" : (Marshal.PtrToStringAnsi(ptr) ?? "");
    }

    [DllImport("kernel32.dll", EntryPoint = "GetModuleHandleW", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr GetModuleHandle(string lpModuleName);

    [DllImport("kernel32.dll", EntryPoint = "LoadLibraryExW", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr LoadLibraryEx(string fileName, IntPtr file, uint flags);

    [DllImport("kernel32.dll", EntryPoint = "LoadLibraryW", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern IntPtr LoadLibrary(string fileName);
}
