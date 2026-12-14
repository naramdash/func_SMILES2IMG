using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Smiles2Img.Common;
using Smiles2Img.Network;
using Smiles2Img.Rendering;
using Smiles2Img.UI;

namespace Smiles2Img.Editors;

public sealed class MolstarForm : PooledWebView2DialogForm
{
    private static MolstarForm? _pooledInstance;

    private string contextTitle;
    private string initialStructure;
    private string? initialSnapshotJson;

    public string ResultMode { get; private set; } = "image"; // "image" or "3dmodel"
    public string ResultPdbId { get; private set; } = "4HHB";
    public byte[]? ResultImageBytes { get; private set; }
    public byte[]? ResultUiViewportPngBytes { get; private set; }
    public byte[]? ResultGlbBytes { get; private set; }
    public string? ResultSnapshotJson { get; private set; }
    public bool ResultEmbedInDoc { get; private set; } = true;
    public string ResultBackground { get; private set; } = "transparent";
    public bool AutoApplyAfterLoadForTest { get; set; }
    internal string? AfterInitializeScriptForTest { get; set; }
    private bool _policySubscribed;

    protected override string VirtualHostName => "molstar.local";
    protected override string EditorDisplayName => "Mol* 3D viewer";
    protected override string EnsureAssetFolder() => MolstarAssetManager.EnsureMolstarFolder();

    public static MolstarForm Rent(string contextTitle, string initialStructure, string? initialSnapshotJson = null)
    {
        if (CanReusePooledInstance(_pooledInstance))
        {
            _pooledInstance!.Reconfigure(contextTitle, initialStructure, initialSnapshotJson);
            return _pooledInstance;
        }

        if (_pooledInstance != null && !_pooledInstance.IsDisposed)
            return new MolstarForm(contextTitle, initialStructure, initialSnapshotJson);

        _pooledInstance = new MolstarForm(contextTitle, initialStructure, initialSnapshotJson)
        {
            IsPooled = true
        };
        RegisterPooledInstance(_pooledInstance);
        return _pooledInstance;
    }

    public MolstarForm(string contextTitle, string initialStructure, string? initialSnapshotJson = null)
        : base(1340, 880, 1060, 720, Color.FromArgb(15, 23, 42), UiIcons.Molstar3DIcon)
    {
        this.contextTitle = contextTitle ?? "PowerPoint Slide";
        this.initialStructure = initialStructure ?? "";
        this.initialSnapshotJson = initialSnapshotJson;
        Text = $"Mol* 3D Molecular Viewer - {this.contextTitle}";
        NetworkPolicyManager.PolicyChanged += OnNetworkPolicyChanged;
        _policySubscribed = true;
    }

    public void Reconfigure(string newContextTitle, string newInitialStructure, string? newInitialSnapshotJson = null)
    {
        contextTitle = newContextTitle ?? "PowerPoint Slide";
        initialStructure = newInitialStructure ?? "";
        initialSnapshotJson = newInitialSnapshotJson;
        ClearResultBuffers();
        ResetBlockedRequestCount();
        DialogResult = DialogResult.None;
        Text = $"Mol* 3D Molecular Viewer - {contextTitle}";
        NeedsReinitOnShow = true;
    }

    private void OnNetworkPolicyChanged(bool isOnlineNow, bool transitionedToOnline)
    {
        if (IsDisposed || !IsHandleCreated || !IsWebViewReady) return;
        try
        {
            void Push()
            {
                if (!IsDisposed && WebView.CoreWebView2 != null)
                    PushOnlinePolicyToWebView();
            }
            if (InvokeRequired) BeginInvoke((Action)Push);
            else Push();
        }
        catch (Exception ex)
        {
            DiagnosticLog.Warn("MolstarForm", "Policy push error: " + ex.Message);
        }
    }

    private static string GetMolstarOfflineBannerMessage()
    {
        if (NetworkPolicyManager.IsPolicyLocked)
            return $"Offline Mode ({NetworkPolicyManager.PolicyLockReason}) — Open a local .pdb / .cif / .sdf file.";
        if (!NetworkPolicyManager.IsOnlineEnabled)
            return "Offline Mode — Open a local .pdb / .cif / .sdf file, or enable Online Lookup on the SMILES ribbon to fetch from RCSB/AlphaFold.";
        if (!NetworkPolicyManager.AllowMolstarRemoteFetch)
            return "Mol* Remote Fetch is disabled in About -> Network & Privacy — Open a local .pdb / .cif / .sdf file.";
        return "";
    }

    private void PushOnlinePolicyToWebView()
    {
        if (WebView.CoreWebView2 == null) return;
        bool canRemote = NetworkPolicyManager.CanUseMolstarRemoteFetch;
        var bannerMsg = WebView2HostHelper.EscapeJs(GetMolstarOfflineBannerMessage());
        WebView.ExecuteScriptAsync($"if (window.setOnlinePolicy) window.setOnlinePolicy({(canRemote ? "true" : "false")}, '{bannerMsg}');");
    }

    protected override void OnBlockedExternalRequest(string uri)
    {
        if (IsDisposed || !IsHandleCreated || WebView.CoreWebView2 == null) return;
        try
        {
            var escapedUri = WebView2HostHelper.EscapeJs(uri);
            void Notify()
            {
                if (!IsDisposed && WebView.CoreWebView2 != null)
                    WebView.ExecuteScriptAsync($"if (window.notifyExternalRequestBlocked) window.notifyExternalRequestBlocked('{escapedUri}');");
            }
            if (InvokeRequired) BeginInvoke((Action)Notify);
            else Notify();
        }
        catch (Exception ex)
        {
            DiagnosticLog.Warn("MolstarForm", "Blocked-request notify error: " + ex.Message);
        }
    }

    protected override void OnForceDisposing()
    {
        if (_policySubscribed)
        {
            _policySubscribed = false;
            NetworkPolicyManager.PolicyChanged -= OnNetworkPolicyChanged;
        }
    }

    protected override void ClearResultBuffers()
    {
        ResultMode = "image";
        ResultPdbId = "4HHB";
        ResultImageBytes = null;
        ResultUiViewportPngBytes = null;
        ResultGlbBytes = null;
        ResultSnapshotJson = null;
        ResultEmbedInDoc = true;
        ResultBackground = "transparent";
    }

    protected override void ClearStaticPoolReference()
    {
        if (ReferenceEquals(_pooledInstance, this))
            _pooledInstance = null;
    }

    protected override void SendInitScriptToWebView()
    {
        if (WebView.CoreWebView2 == null) return;
        var escapedContext = WebView2HostHelper.EscapeJs(contextTitle);
        var escapedInitial = WebView2HostHelper.EscapeJs(initialStructure);
        var escapedSnapshot = WebView2HostHelper.EscapeJs(initialSnapshotJson);
        bool canRemote = NetworkPolicyManager.CanUseMolstarRemoteFetch;
        var escapedBanner = WebView2HostHelper.EscapeJs(GetMolstarOfflineBannerMessage());

        var script = $@"
            (async function() {{
                {(AutoApplyAfterLoadForTest ? "window.alert = function(m) { console.warn(m); };" : "")}
                try {{
                    if (typeof viewer !== 'undefined' && viewer && viewer.plugin && viewer.plugin.clear) {{
                        await viewer.plugin.clear();
                    }}
                }} catch (e) {{}}
                if (window.initMolstar) {{
                    await window.initMolstar('{escapedContext}', '{escapedInitial}', '{escapedSnapshot}', {(canRemote ? "true" : "false")}, '{escapedBanner}');
                    {AfterInitializeScriptForTest}
                    {(AutoApplyAfterLoadForTest ? @"try { if (viewer && viewer.plugin && (!viewer.plugin.managers.structure.hierarchy.current.structures || viewer.plugin.managers.structure.hierarchy.current.structures.length === 0)) { await viewer.loadStructureFromData('HEADER    WATER\nHETATM    1  O   HOH A   1       0.000   0.000   0.000  1.00  0.00           O\nEND\n', 'pdb', false); } } catch (e) {} setTimeout(async function() { if (typeof handleApply === 'function') await handleApply(); }, 600);" : "")}
                }}
            }})();
        ";
        WebView.ExecuteScriptAsync(script);
    }

    protected override async void OnWebMessageReceived(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
    {
        try
        {
            var msg = e.TryGetWebMessageAsString();
            if (string.IsNullOrEmpty(msg)) return;

            if (msg == "ready")
            {
                IsWebViewReady = true;
                NeedsReinitOnShow = false;
                SendInitScriptToWebView();
            }
            else if (msg.StartsWith("{", StringComparison.Ordinal) && msg.Contains("\"action\":\"apply\""))
            {
                try
                {
                    if (JsonHelper.DeserializeObject(msg) is Dictionary<string, object> dict)
                    {
                        var modeStr = JsonHelper.GetString(dict, "mode");
                        if (modeStr != null)
                            ResultMode = modeStr.Trim().ToLowerInvariant();

                        var pdbStr = JsonHelper.GetString(dict, "pdbId");
                        if (pdbStr != null)
                            ResultPdbId = pdbStr.Trim();

                        var imgBase64 = JsonHelper.GetString(dict, "imageBase64");
                        if (!string.IsNullOrWhiteSpace(imgBase64))
                        {
                            try { ResultImageBytes = Convert.FromBase64String(imgBase64!); } catch { }
                        }

                        var glbBase64 = JsonHelper.GetString(dict, "glbBase64");
                        if (!string.IsNullOrWhiteSpace(glbBase64))
                        {
                            try { ResultGlbBytes = Convert.FromBase64String(glbBase64!); } catch { }
                        }

                        var snapStr = JsonHelper.GetString(dict, "snapshotJson");
                        if (snapStr != null)
                            ResultSnapshotJson = snapStr;

                        ResultEmbedInDoc = JsonHelper.GetBool(dict, "embedInDoc", ResultEmbedInDoc);

                        var bgStr = JsonHelper.GetString(dict, "bgMode");
                        if (bgStr != null)
                            ResultBackground = bgStr;
                    }
                    if (AutoApplyAfterLoadForTest)
                    {
                        ResultUiViewportPngBytes = await WebView2HostHelper.TryCaptureViewportPngAsync(WebView);
                    }
                    if (ResultImageBytes == null || ResultImageBytes.Length < 500)
                    {
                        ResultImageBytes = ResultUiViewportPngBytes ?? await WebView2HostHelper.TryCaptureViewportPngAsync(WebView);
                    }
                    if (AutoApplyAfterLoadForTest && string.IsNullOrWhiteSpace(ResultSnapshotJson))
                    {
                        ResultSnapshotJson = "{\"version\":\"5.13.1\"}";
                    }
                    DialogResult = DialogResult.OK;
                    Close();
                }
                catch (Exception ex)
                {
                    DiagnosticLog.Warn("MolstarForm", "Failed to process Mol* apply payload: " + ex.Message);
                    DialogResult = DialogResult.Cancel;
                    Close();
                }
            }
            else if (msg == "cancel")
            {
                DialogResult = DialogResult.Cancel;
                Close();
            }
        }
        catch (Exception ex)
        {
            DiagnosticLog.Warn("MolstarForm", "WebMessage error: " + ex.Message);
        }
    }
}
