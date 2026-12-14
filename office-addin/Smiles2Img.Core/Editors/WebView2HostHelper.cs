using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using Smiles2Img.Network;
using Smiles2Img.Rendering;
using Smiles2Img.UI;

namespace Smiles2Img.Editors;

/// <summary>
/// Shared WebView2 host initialization, DPI window sizing, viewport preview capture,
/// and JS string escaping helpers used by KetcherForm and MolstarForm.
/// Shares a single CoreWebView2Environment per Office host process to halve Chromium memory overhead.
/// </summary>
internal static class WebView2HostHelper
{
    private static readonly SemaphoreSlim EnvironmentGate = new(1, 1);
    private static CoreWebView2Environment? _processSharedEnvironment;
    private static int _tempCleanupScheduled;

    public static void ApplyDpiScaledWindowBounds(Form form, int targetBaseW, int targetBaseH, int minClientW, int minClientH)
    {
        float dpiScale = DialogHelper.GetDpiScale(form);
        var screen = Screen.FromControl(form) ?? Screen.PrimaryScreen;
        int maxW = (int)(screen.WorkingArea.Width * 0.94);
        int maxH = (int)(screen.WorkingArea.Height * 0.94);
        int clampedMinW = Math.Min(minClientW, maxW);
        int clampedMinH = Math.Min(minClientH, maxH);
        int targetW = Math.Min(Math.Max((int)(targetBaseW * dpiScale), clampedMinW), maxW);
        int targetH = Math.Min(Math.Max((int)(targetBaseH * dpiScale), clampedMinH), maxH);
        form.ClientSize = new Size(targetW, targetH);
        form.MinimumSize = new Size(Math.Min(Math.Min(880, minClientW), screen.WorkingArea.Width), Math.Min(Math.Min(600, minClientH), screen.WorkingArea.Height));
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

        CoreWebView2Environment env;
        await EnvironmentGate.WaitAsync();
        try
        {
            try
            {
                _processSharedEnvironment ??= await CoreWebView2Environment.CreateAsync(null, procUserDataFolder, null);
                env = _processSharedEnvironment;
                await webView.EnsureCoreWebView2Async(env);
            }
            catch (Exception ex) when (ex.HResult == unchecked((int)0x800700AA) ||
                                       ex.Message.Contains("0x800700AA") ||
                                       ex.Message.IndexOf("in use", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                // Fallback to a dedicated unique session directory if locked by an orphaned browser process
                string fallbackFolder = Path.Combine(Path.GetTempPath(), "Smiles2Img_WV2_" + procName + "_" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(fallbackFolder);
                _processSharedEnvironment = await CoreWebView2Environment.CreateAsync(null, fallbackFolder, null);
                env = _processSharedEnvironment;
                await webView.EnsureCoreWebView2Async(env);
            }
            catch
            {
                _processSharedEnvironment = null;
                throw;
            }
        }
        finally
        {
            EnvironmentGate.Release();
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
