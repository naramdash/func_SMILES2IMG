using System;
using System.Collections.Concurrent;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using Smiles2Img.Rendering;
using Smiles2Img.Network;
using Smiles2Img.UI;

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

/// <summary>
/// Shared WebView2 host initialization, DPI window sizing, viewport preview capture,
/// and JS string escaping helpers used by KetcherForm and MolstarForm.
/// Shares a single CoreWebView2Environment per Office host process to halve Chromium memory overhead.
/// </summary>
internal static class WebView2HostHelper
{
    private static CoreWebView2Environment? _processSharedEnvironment;
    private static int _tempCleanupScheduled;

    public static void ApplyDpiScaledWindowBounds(Form form, int targetBaseW, int targetBaseH, int minClientW, int minClientH)
    {
        float dpiScale = DialogHelper.GetDpiScale(form);
        var screen = Screen.FromControl(form) ?? Screen.PrimaryScreen;
        int targetW = Math.Min((int)(targetBaseW * dpiScale), (int)(screen.WorkingArea.Width * 0.94));
        int targetH = Math.Min((int)(targetBaseH * dpiScale), (int)(screen.WorkingArea.Height * 0.94));
        form.ClientSize = new Size(Math.Max(targetW, minClientW), Math.Max(targetH, minClientH));
        form.MinimumSize = new Size(Math.Min(880, screen.WorkingArea.Width), Math.Min(600, screen.WorkingArea.Height));
        form.StartPosition = FormStartPosition.CenterParent;
    }

    public static async Task<CoreWebView2Environment> InitializeWebViewCoreAsync(
        WebView2 webView,
        string virtualHostName,
        string assetFolder,
        Action<string>? onBlockedRequest = null)
    {
        NativeIndigo.EnsureWebView2Loader();
        ScheduleOrphanedTempFolderCleanup();

        var baseUserDataFolder = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "Smiles2Img", "WebView2UserData");
        Directory.CreateDirectory(baseUserDataFolder);

        // One shared Chromium browser environment per Office host process (Excel / Word / PowerPoint)
        // serves both Ketcher (ketcher.local) and Mol* (molstar.local) without duplicating Chromium processes.
        string procName = Process.GetCurrentProcess().ProcessName;
        var procUserDataFolder = Path.Combine(baseUserDataFolder, procName);
        Directory.CreateDirectory(procUserDataFolder);

        try
        {
            _processSharedEnvironment ??= await CoreWebView2Environment.CreateAsync(null, procUserDataFolder, null);
            await webView.EnsureCoreWebView2Async(_processSharedEnvironment);
        }
        catch (Exception ex) when (ex.HResult == unchecked((int)0x800700AA) ||
                                   ex.Message.Contains("0x800700AA") ||
                                   ex.Message.IndexOf("in use", StringComparison.OrdinalIgnoreCase) >= 0)
        {
            // Fallback to a dedicated unique session directory if locked by an orphaned browser process
            string fallbackFolder = Path.Combine(Path.GetTempPath(), "Smiles2Img_WV2_" + procName + "_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(fallbackFolder);
            _processSharedEnvironment = await CoreWebView2Environment.CreateAsync(null, fallbackFolder, null);
            await webView.EnsureCoreWebView2Async(_processSharedEnvironment);
        }

        webView.CoreWebView2.Settings.IsStatusBarEnabled = false;
        webView.CoreWebView2.Settings.AreDefaultContextMenusEnabled = true;

        webView.CoreWebView2.SetVirtualHostNameToFolderMapping(
            virtualHostName,
            assetFolder,
            CoreWebView2HostResourceAccessKind.Allow);

        // Real-time Chromium-level network firewall: dynamically reads NetworkPolicyManager per request
        // so pooled WebView2 instances immediately reflect Ribbon Online Lookup toggles without restart.
        webView.CoreWebView2.AddWebResourceRequestedFilter("*", CoreWebView2WebResourceContext.All);
        webView.CoreWebView2.WebResourceRequested += (_, args) =>
        {
            var uri = args.Request?.Uri;
            if (!NetworkPolicyManager.ShouldBlockWebViewRequest(virtualHostName, uri))
                return;

            args.Response = webView.CoreWebView2.Environment.CreateWebResourceResponse(
                null,
                403,
                "Blocked by Offline Mode",
                "Content-Type: text/plain; charset=utf-8");

            DiagnosticLog.Warn("WebView2Firewall", $"Blocked external request from {virtualHostName}: {uri}");
            try { onBlockedRequest?.Invoke(uri ?? ""); } catch { }
        };

        return _processSharedEnvironment;
    }

    private static void ScheduleOrphanedTempFolderCleanup()
    {
        if (Interlocked.Exchange(ref _tempCleanupScheduled, 1) != 0)
            return;

        ThreadPool.QueueUserWorkItem(_ =>
        {
            try
            {
                var cutoff = DateTime.UtcNow.AddDays(-1);
                var tempRoot = Path.GetTempPath();
                foreach (var dir in Directory.GetDirectories(tempRoot, "Smiles2Img_WV2_*"))
                {
                    try
                    {
                        if (Directory.GetLastWriteTimeUtc(dir) < cutoff)
                            Directory.Delete(dir, recursive: true);
                    }
                    catch { }
                }
            }
            catch { }
        });
    }

    public static async Task<byte[]?> TryCaptureViewportPngAsync(WebView2 webView)
    {
        if (webView.CoreWebView2 == null) return null;
        try
        {
            using var uiMs = new MemoryStream();
            await webView.CoreWebView2.CapturePreviewAsync(CoreWebView2CapturePreviewImageFormat.Png, uiMs);
            return uiMs.ToArray();
        }
        catch
        {
            return null;
        }
    }

    public static string EscapeJs(string? s)
    {
        if (string.IsNullOrEmpty(s)) return "";
        var sb = new StringBuilder(s!.Length + 16);
        foreach (char ch in s)
        {
            switch (ch)
            {
                case '\\': sb.Append("\\\\"); break;
                case '\'': sb.Append("\\'"); break;
                case '"': sb.Append("\\\""); break;
                case '\r': break;
                case '\n': sb.Append("\\n"); break;
                case '\t': sb.Append("\\t"); break;
                case '\u2028': sb.Append("\\u2028"); break;
                case '\u2029': sb.Append("\\u2029"); break;
                default: sb.Append(ch); break;
            }
        }
        return sb.ToString();
    }
}
