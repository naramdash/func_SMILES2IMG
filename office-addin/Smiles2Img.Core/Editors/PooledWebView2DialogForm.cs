using System;
using System.Collections.Generic;
using System.Drawing;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using Smiles2Img.UI;

namespace Smiles2Img.Editors;

/// <summary>
/// Shared base class for pooled WebView2 editor dialogs (KetcherForm and MolstarForm).
/// Centralizes WebView2 lifecycle, shared-environment initialization, result buffer cleanup
/// when returned to pool, and deterministic teardown on Office add-in shutdown.
/// </summary>
public abstract class PooledWebView2DialogForm : Form
{
    private static readonly object RegistrySync = new();
    private static readonly List<PooledWebView2DialogForm> ActivePooledForms = new();

    protected readonly WebView2 WebView;
    protected bool IsWebViewReady;
    protected bool NeedsReinitOnShow;
    private bool _initialized;
    private bool _forceDispose;

    public bool IsPooled { get; protected set; }
    public int BlockedExternalRequestCount { get; private set; }

    protected void ResetBlockedRequestCount() => BlockedExternalRequestCount = 0;
    protected virtual void OnBlockedExternalRequest(string uri) { }
    protected virtual void OnForceDisposing() { }

    protected static bool CanReusePooledInstance(PooledWebView2DialogForm? instance)
        => instance != null && !instance.IsDisposed && !instance.Visible && (!instance.IsHandleCreated || !instance.InvokeRequired);

    protected PooledWebView2DialogForm(
        int targetBaseW,
        int targetBaseH,
        int minClientW,
        int minClientH,
        Color backColor,
        Icon? icon)
    {
        WebView2HostHelper.ApplyDpiScaledWindowBounds(this, targetBaseW, targetBaseH, minClientW, minClientH);
        BackColor = backColor;

        if (icon != null)
        {
            try { Icon = icon; } catch { }
        }

        WebView = new WebView2
        {
            Dock = DockStyle.Fill
        };
        Controls.Add(WebView);

        VisibleChanged += async (_, _) =>
        {
            if (!Visible) return;
            if (!_initialized)
            {
                _initialized = true;
                await InitializeWebViewAsync();
            }
            else if (NeedsReinitOnShow && IsWebViewReady)
            {
                NeedsReinitOnShow = false;
                SendInitScriptToWebView();
            }
        };
    }

    protected static void RegisterPooledInstance(PooledWebView2DialogForm form)
    {
        lock (RegistrySync)
        {
            if (!ActivePooledForms.Contains(form))
                ActivePooledForms.Add(form);
        }
    }

    protected abstract string VirtualHostName { get; }
    protected abstract string EditorDisplayName { get; }
    protected abstract string EnsureAssetFolder();
    protected abstract void SendInitScriptToWebView();
    protected abstract void OnWebMessageReceived(object? sender, CoreWebView2WebMessageReceivedEventArgs e);
    protected abstract void ClearResultBuffers();
    protected abstract void ClearStaticPoolReference();

    private async Task InitializeWebViewAsync()
    {
        try
        {
            var assetFolder = EnsureAssetFolder();
            await WebView2HostHelper.InitializeWebViewCoreAsync(
                WebView,
                VirtualHostName,
                assetFolder,
                uri =>
                {
                    BlockedExternalRequestCount++;
                    OnBlockedExternalRequest(uri);
                });

            if (IsDisposed || Disposing || WebView.IsDisposed || WebView.CoreWebView2 == null)
                return;

            WebView.CoreWebView2.WebMessageReceived += OnWebMessageReceived;
            WebView.CoreWebView2.Navigate($"https://{VirtualHostName}/index.html");
        }
        catch (Exception ex)
        {
            _forceDispose = true;
            ClearStaticPoolReference();
            if (IsDisposed || Disposing) return;
            string msg = ex.Message;
            if (ex is DllNotFoundException || ex.GetType().Name.Contains("WebView2"))
            {
                msg += "\n\n(Please verify that the Microsoft Edge WebView2 Runtime is installed.)";
            }
            DialogHelper.ShowError($"An error occurred while initializing {EditorDisplayName}:\n" + msg, this);
            if (!IsDisposed) Close();
        }
    }

    public void ForceDispose()
    {
        _forceDispose = true;
        ClearStaticPoolReference();
        if (IsDisposed) return;

        try
        {
            if (IsHandleCreated && InvokeRequired)
            {
                Invoke((Action)(() => base.Dispose()));
                return;
            }
        }
        catch { }

        try { base.Dispose(); } catch { }
    }

    /// <summary>
    /// Deterministically disposes all pooled WebView2 windows on Office add-in shutdown
    /// (Excel AutoClose, Word/PowerPoint OnDisconnection) so no Chromium processes linger.
    /// </summary>
    public static void DisposeAllPooled()
    {
        PooledWebView2DialogForm[] snapshot;
        lock (RegistrySync)
        {
            snapshot = ActivePooledForms.ToArray();
            ActivePooledForms.Clear();
        }

        foreach (var form in snapshot)
        {
            try { form.ForceDispose(); } catch { }
        }
    }

    protected override void Dispose(bool disposing)
    {
        if (IsPooled && !_forceDispose)
        {
            // Release large transient PNG/GLB buffers once the caller's using-block finishes.
            ClearResultBuffers();
            return;
        }

        lock (RegistrySync)
            ActivePooledForms.Remove(this);

        if (disposing)
        {
            try { OnForceDisposing(); } catch { }
            ClearResultBuffers();
            WebView?.Dispose();
        }
        base.Dispose(disposing);
    }
}
