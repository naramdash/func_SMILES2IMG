using System;
using System.Collections.Concurrent;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Security.Cryptography;
using System.Threading;

namespace Smiles2Img.Editors;

/// <summary>
/// Shared offline web bundle extractor and SHA-256 version fingerprint verifier
/// for embedded WebView2 assets (EPAM Ketcher 2D and Mol* 3D).
/// </summary>
public static class EmbeddedAssetExtractor
{
    private static readonly ConcurrentDictionary<string, string> FingerprintCache = new(StringComparer.Ordinal);

    public static string EnsureExtracted(ref string? cachedFolder, string devSubfolderName, string cacheSubfolderName, string resourceName)
    {
        if (cachedFolder != null && File.Exists(Path.Combine(cachedFolder, "index.html")))
            return cachedFolder;

        var baseDir = AppDomain.CurrentDomain.BaseDirectory;
        var devFolder = Path.Combine(baseDir, "assets", devSubfolderName);
        if (File.Exists(Path.Combine(devFolder, "index.html")))
        {
            cachedFolder = devFolder;
            return devFolder;
        }

        var targetDir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "Smiles2Img", cacheSubfolderName);

        var indexPath = Path.Combine(targetDir, "index.html");
        var manifestPath = Path.Combine(targetDir, ".version");

        var assembly = typeof(EmbeddedAssetExtractor).Assembly;
        var currentVersion = GetBundleFingerprint(resourceName, assembly);

        if (IsUpToDate(indexPath, manifestPath, currentVersion))
        {
            cachedFolder = targetDir;
            return targetDir;
        }

        Mutex? mutex = null;
        bool acquired = false;
        try
        {
            mutex = new Mutex(false, $"Local\\Smiles2Img_AssetExtract_{cacheSubfolderName}");
            try
            {
                acquired = mutex.WaitOne(TimeSpan.FromSeconds(15));
            }
            catch (AbandonedMutexException)
            {
                acquired = true;
            }

            if (!IsUpToDate(indexPath, manifestPath, currentVersion))
            {
                Directory.CreateDirectory(targetDir);
                using var stream = assembly.GetManifestResourceStream(resourceName);
                if (stream != null)
                {
                    using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
                    foreach (var entry in archive.Entries)
                    {
                        var destPath = Path.Combine(targetDir, entry.FullName);
                        var dir = Path.GetDirectoryName(destPath);
                        if (!string.IsNullOrEmpty(dir))
                            Directory.CreateDirectory(dir);

                        if (string.IsNullOrEmpty(entry.Name)) continue;
                        entry.ExtractToFile(destPath, overwrite: true);
                    }
                    try { File.WriteAllText(manifestPath, currentVersion); } catch { }
                }
            }
        }
        finally
        {
            if (acquired && mutex != null)
            {
                try { mutex.ReleaseMutex(); } catch { }
            }
            mutex?.Dispose();
        }

        cachedFolder = targetDir;
        return targetDir;
    }

    private static bool IsUpToDate(string indexPath, string manifestPath, string currentVersion)
    {
        try
        {
            return File.Exists(indexPath) &&
                   File.Exists(manifestPath) &&
                   string.Equals(File.ReadAllText(manifestPath).Trim(), currentVersion, StringComparison.OrdinalIgnoreCase);
        }
        catch
        {
            return false;
        }
    }

    public static string GetBundleFingerprint(string resourceName, Assembly? assembly = null)
    {
        assembly ??= typeof(EmbeddedAssetExtractor).Assembly;
        var cacheKey = (assembly.FullName ?? "") + "|" + resourceName;
        return FingerprintCache.GetOrAdd(cacheKey, _ => ComputeBundleFingerprint(resourceName, assembly));
    }

    private static string ComputeBundleFingerprint(string resourceName, Assembly assembly)
    {
        var asmVersion = assembly.GetName().Version?.ToString() ?? "1.0.0.0";
        try
        {
            using var stream = assembly.GetManifestResourceStream(resourceName);
            if (stream == null) return asmVersion;

            var zipLength = stream.Length;
            using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
            var indexEntry = archive.GetEntry("index.html");
            if (indexEntry != null)
            {
                using var entryStream = indexEntry.Open();
                using var sha = SHA256.Create();
                var hashBytes = sha.ComputeHash(entryStream);
                var hashHex = BitConverter.ToString(hashBytes).Replace("-", "").Substring(0, 16);
                return $"{asmVersion}-{zipLength}-{hashHex}";
            }
            return $"{asmVersion}-{zipLength}";
        }
        catch
        {
            return asmVersion;
        }
    }
}
