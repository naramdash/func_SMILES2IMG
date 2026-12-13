using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Smiles2Img.UI;

namespace Smiles2Img.Editors;

public sealed class KetcherForm : PooledWebView2DialogForm
{
    private static KetcherForm? _pooledInstance;

    private string cellAddress;
    private string initialStructure;

    public string? ResultSmiles { get; private set; }
    public string? ResultKet { get; private set; }
    public string? ResultMolfile { get; private set; }
    public byte[]? ResultPngBytes { get; private set; }
    public byte[]? ResultUiViewportPngBytes { get; private set; }
    public string ResultBackground { get; private set; } = "transparent";
    public Func<string?, string?, string?>? BeforeAcceptValidator { get; set; }
    /// <summary>
    /// Optional interactive confirmation callback invoked before accepting the Ketcher canvas.
    /// Receives (smiles, ket, ownerHandle) and returns true to accept and close Ketcher,
    /// or false to remain open in Ketcher without discarding the user's drawing.
    /// </summary>
    public Func<string?, string?, IntPtr, bool>? BeforeAcceptConfirm { get; set; }
    public bool AutoApplyAfterLoadForTest { get; set; }
    public bool ToggleWhiteBackgroundForTest { get; set; }

    protected override string VirtualHostName => "ketcher.local";
    protected override string EditorDisplayName => "Ketcher web editor";
    protected override string EnsureAssetFolder() => KetcherAssetManager.EnsureKetcherFolder();

    /// <summary>
    /// Rents a warm, reusable KetcherForm instance so subsequent editor launches open quickly
    /// without re-initializing WebView2 or reloading the Ketcher React bundle.
    /// </summary>
    public static KetcherForm Rent(string cellAddress, string initialStructure)
    {
        if (_pooledInstance != null && !_pooledInstance.IsDisposed)
        {
            _pooledInstance.Reconfigure(cellAddress, initialStructure);
            return _pooledInstance;
        }

        _pooledInstance = new KetcherForm(cellAddress, initialStructure)
        {
            IsPooled = true
        };
        RegisterPooledInstance(_pooledInstance);
        return _pooledInstance;
    }

    public KetcherForm(string cellAddress, string initialStructure)
        : base(1320, 860, 1040, 700, Color.FromArgb(30, 41, 59), UiIcons.ChemicalIcon)
    {
        this.cellAddress = cellAddress ?? "";
        this.initialStructure = initialStructure ?? "";
        UpdateWindowTitle();
    }

    public void Reconfigure(string newCellAddress, string newInitialStructure)
    {
        cellAddress = newCellAddress ?? "";
        initialStructure = newInitialStructure ?? "";
        BeforeAcceptValidator = null;
        BeforeAcceptConfirm = null;
        ClearResultBuffers();
        DialogResult = DialogResult.None;
        UpdateWindowTitle();
        NeedsReinitOnShow = true;
    }

    protected override void ClearResultBuffers()
    {
        ResultSmiles = null;
        ResultKet = null;
        ResultMolfile = null;
        ResultPngBytes = null;
        ResultUiViewportPngBytes = null;
        ResultBackground = "transparent";
    }

    protected override void ClearStaticPoolReference()
    {
        if (ReferenceEquals(_pooledInstance, this))
            _pooledInstance = null;
    }

    private void UpdateWindowTitle()
    {
        string titleContext = cellAddress switch
        {
            "Word" => "Word Document",
            "PowerPoint" => "PowerPoint Slide",
            "Canvas" => "Excel Freeform 2D Picture",
            "" => "Chemical Structure",
            _ => $"Excel [{cellAddress}]"
        };
        Text = $"EPAM Ketcher Molecular Editor - {titleContext}";
    }

    protected override void SendInitScriptToWebView()
    {
        if (WebView.CoreWebView2 == null) return;

        string buttonText = cellAddress switch
        {
            "Word" => "Apply to Document (Ctrl+Enter)",
            "PowerPoint" => "Apply to Slide (Ctrl+Enter)",
            "Canvas" => "Apply to Sheet (Ctrl+Enter)",
            _ => "Apply to Cell (Ctrl+Enter)"
        };
        string badgeText = cellAddress switch
        {
            "Word" => "Word Document (Cursor)",
            "PowerPoint" => "PowerPoint (Active Slide)",
            "Canvas" => "Excel Sheet (Freeform 2D KET)",
            _ => string.IsNullOrEmpty(cellAddress) ? "Chemical Structure" : $"Cell: {cellAddress}"
        };

        var clearOrLoadJs = string.IsNullOrWhiteSpace(initialStructure)
            ? "if (window.ketcher && window.ketcher.setMolecule) { window.ketcher.setMolecule(''); }"
            : "";

        var script = $@"
            currentBackground = 'transparent';
            var dot = document.getElementById('bg-dot'); if (dot) dot.className = 'bg-dot transparent';
            var lbl = document.getElementById('bg-label'); if (lbl) lbl.innerText = 'Background: Transparent';
            if (window.initEditor) {{
                window.initEditor('{WebView2HostHelper.EscapeJs(cellAddress)}', '{WebView2HostHelper.EscapeJs(initialStructure)}');
            }}
            {clearOrLoadJs}
            var b = document.getElementById('btn-apply');
            if (b) b.innerText = '{WebView2HostHelper.EscapeJs(buttonText)}';
            var ind = document.getElementById('cell-indicator');
            if (ind) ind.innerText = '{WebView2HostHelper.EscapeJs(badgeText)}';
        ";
        if (AutoApplyAfterLoadForTest)
        {
            var toggleJs = ToggleWhiteBackgroundForTest ? "if (window.toggleBackground) window.toggleBackground();" : "";
            script += $@"
                (function() {{
                    var attempts = 0;
                    var iv = setInterval(function() {{
                        attempts++;
                        if (window.ketcher && window.ketcher.editor && window.ketcher.editor.render && window.ketcher.editor.render.paper) {{
                            clearInterval(iv);
                            setTimeout(function() {{
                                {toggleJs}
                                if (window.onApply) window.onApply();
                            }}, 1000);
                        }} else if (attempts > 100) {{
                            clearInterval(iv);
                            if (window.onApply) window.onApply();
                        }}
                    }}, 100);
                }})();
            ";
        }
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
                    var serializer = new System.Web.Script.Serialization.JavaScriptSerializer { MaxJsonLength = int.MaxValue };
                    var dict = serializer.Deserialize<Dictionary<string, object>>(msg);
                    if (dict != null)
                    {
                        if (dict.TryGetValue("smiles", out var s) && s is string smilesStr)
                            ResultSmiles = smilesStr.Trim();
                        if (dict.TryGetValue("ket", out var k) && k is string ketStr)
                            ResultKet = ketStr;
                        if (dict.TryGetValue("molfile", out var m) && m is string molStr)
                            ResultMolfile = molStr;
                        if (dict.TryGetValue("background", out var bg) && bg is string bgStr && !string.IsNullOrWhiteSpace(bgStr))
                            ResultBackground = bgStr.Trim();
                        if (dict.TryGetValue("imageBase64", out var img) && img is string imgBase64 && !string.IsNullOrWhiteSpace(imgBase64))
                        {
                            try { ResultPngBytes = Convert.FromBase64String(imgBase64); } catch { }
                        }
                    }
                    if (BeforeAcceptConfirm != null && !BeforeAcceptConfirm(ResultSmiles, ResultKet, Handle))
                    {
                        ClearResultBuffers();
                        return;
                    }
                    if (BeforeAcceptValidator != null)
                    {
                        var validationWarning = BeforeAcceptValidator(ResultSmiles, ResultKet);
                        if (!string.IsNullOrWhiteSpace(validationWarning))
                        {
                            ClearResultBuffers();
                            DialogHelper.ShowWarning(validationWarning!, Handle);
                            return;
                        }
                    }
                    if (AutoApplyAfterLoadForTest)
                    {
                        ResultUiViewportPngBytes = await WebView2HostHelper.TryCaptureViewportPngAsync(WebView);
                    }
                    DialogResult = DialogResult.OK;
                    Close();
                }
                catch
                {
                    DialogResult = DialogResult.Cancel;
                    Close();
                }
            }
            else if (msg.StartsWith("apply:", StringComparison.Ordinal))
            {
                ResultSmiles = msg.Substring("apply:".Length);
                if (BeforeAcceptConfirm != null && !BeforeAcceptConfirm(ResultSmiles, ResultKet, Handle))
                {
                    ClearResultBuffers();
                    return;
                }
                if (BeforeAcceptValidator != null)
                {
                    var validationWarning = BeforeAcceptValidator(ResultSmiles, ResultKet);
                    if (!string.IsNullOrWhiteSpace(validationWarning))
                    {
                        ClearResultBuffers();
                        DialogHelper.ShowWarning(validationWarning!, Handle);
                        return;
                    }
                }
                DialogResult = DialogResult.OK;
                Close();
            }
            else if (msg == "cancel")
            {
                DialogResult = DialogResult.Cancel;
                Close();
            }
        }
        catch { }
    }
}
