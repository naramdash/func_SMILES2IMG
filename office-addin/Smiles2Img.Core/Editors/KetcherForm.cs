using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Smiles2Img.Common;
using Smiles2Img.Rendering;
using Smiles2Img.UI;

namespace Smiles2Img.Editors;

public sealed class KetcherForm : PooledWebView2DialogForm
{
    private static KetcherForm? _pooledInstance;

    private string cellAddress;
    private string initialStructure;
    private string? initialStyle;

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
    internal bool AutoApplyAfterLoadForTest { get; set; }
    internal bool ToggleWhiteBackgroundForTest { get; set; }
    internal string? KeymapProbeScriptForTest { get; set; }
    internal bool OpenShortcutsModalForCaptureForTest { get; set; }
    public string? ResultKeymapProbeJson { get; private set; }

    protected override string VirtualHostName => "ketcher.local";
    protected override string EditorDisplayName => "Ketcher web editor";
    protected override string EnsureAssetFolder() => KetcherAssetManager.EnsureKetcherFolder();

    /// <summary>
    /// Rents a warm, reusable KetcherForm instance so subsequent editor launches open quickly
    /// without re-initializing WebView2 or reloading the Ketcher React bundle.
    /// </summary>
    public static KetcherForm Rent(string cellAddress, string initialStructure, string? initialStyle = null)
    {
        if (CanReusePooledInstance(_pooledInstance))
        {
            _pooledInstance!.Reconfigure(cellAddress, initialStructure, initialStyle);
            return _pooledInstance;
        }

        // If a pooled instance is currently visible (re-entrant open) or bound to another thread,
        // return an isolated non-pooled instance so we never mutate a live session.
        if (_pooledInstance != null && !_pooledInstance.IsDisposed)
            return new KetcherForm(cellAddress, initialStructure, initialStyle);

        _pooledInstance = new KetcherForm(cellAddress, initialStructure, initialStyle)
        {
            IsPooled = true
        };
        RegisterPooledInstance(_pooledInstance);
        return _pooledInstance;
    }

    public KetcherForm(string cellAddress, string initialStructure, string? initialStyle = null)
        : base(1320, 860, 1040, 700, Color.FromArgb(30, 41, 59), UiIcons.ChemicalIcon)
    {
        this.cellAddress = cellAddress ?? "";
        this.initialStructure = initialStructure ?? "";
        this.initialStyle = string.IsNullOrWhiteSpace(initialStyle) ? null : initialStyle!.Trim();
        UpdateWindowTitle();
    }

    public void Reconfigure(string newCellAddress, string newInitialStructure, string? newInitialStyle = null)
    {
        cellAddress = newCellAddress ?? "";
        initialStructure = newInitialStructure ?? "";
        initialStyle = string.IsNullOrWhiteSpace(newInitialStyle) ? null : newInitialStyle!.Trim();
        BeforeAcceptValidator = null;
        BeforeAcceptConfirm = null;
        ClearResultBuffers();
        ResetBlockedRequestCount();
        DialogResult = DialogResult.None;
        UpdateWindowTitle();
        NeedsReinitOnShow = true;
    }

    /// <summary>
    /// Builds ChemDraw-proportioned Ketcher canvas options aligned with <see cref="MoleculeRenderer"/>
    /// (Kekule dearomatization, 18% bond spacing, Arial typography, skeletal hetero hydrogens, and
    /// Standard Color by default), automatically synchronizing B&amp;W / carbon / thickness / stereo flags
    /// when re-editing a cell or shape with an existing <c>style</c> string (e.g. <c>preset=acs</c>).
    /// </summary>
    public static Dictionary<string, object> BuildCanvasOptions(string? styleText, out bool initialWhiteBackground)
    {
        initialWhiteBackground = false;
        bool atomColoring = true;
        double bondThickness = 1.5;
        double bondSpacing = 18.0;
        bool carbonExplicitly = false;
        string showHydrogenLabels = "Hetero";
        bool showStereoFlags = false;

        if (!string.IsNullOrWhiteSpace(styleText) &&
            RenderOptions.TryParse(styleText, null, out var parsed, out _))
        {
            atomColoring = parsed.Theme is ColorTheme.Color or ColorTheme.Dark;
            bondSpacing = Math.Max(10.0, Math.Min(35.0, parsed.EffectiveBondSpacingPercent));
            bondThickness = parsed.EffectiveThickness <= 1.15
                ? 1.2
                : (parsed.EffectiveThickness >= 1.75 ? 2.0 : 1.5);
            carbonExplicitly = parsed.CarbonMode == CarbonLabelMode.All;
            showHydrogenLabels = parsed.CarbonMode switch
            {
                CarbonLabelMode.All => "On",
                CarbonLabelMode.Methyl => "Terminal and Hetero",
                _ => "Hetero"
            };
            showStereoFlags = parsed.EnhancedStereo;
            initialWhiteBackground = string.Equals(parsed.Background, "white", StringComparison.OrdinalIgnoreCase);
        }

        const double bondLengthPx = 40.0;
        double bondSpacingPx = Math.Round(bondLengthPx * bondSpacing / 100.0, 2);

        return new Dictionary<string, object>
        {
            ["atomColoring"] = atomColoring,
            ["font"] = "30px Arial",
            ["fontsz"] = 14,
            ["fontszUnit"] = "px",
            ["fontszInPx"] = 14,
            ["fontszsub"] = 11,
            ["fontszsubUnit"] = "px",
            ["fontszsubInPx"] = 11,
            ["bondLength"] = bondLengthPx,
            ["bondLengthUnit"] = "px",
            ["microModeScale"] = bondLengthPx,
            ["bondSpacing"] = (int)Math.Round(bondSpacing),
            ["bondSpacingInPx"] = bondSpacingPx,
            ["bondThickness"] = bondThickness,
            ["bondThicknessUnit"] = "px",
            ["bondThicknessInPx"] = bondThickness,
            ["stereoBondWidth"] = 5,
            ["stereoBondWidthUnit"] = "px",
            ["stereoBondWidthInPx"] = 5,
            ["hashSpacing"] = 2.2,
            ["hashSpacingUnit"] = "px",
            ["hashSpacingInPx"] = 2.2,
            ["reactionComponentMarginSize"] = 20,
            ["reactionComponentMarginSizeUnit"] = "px",
            ["imageResolution"] = 600,
            ["aromaticCircle"] = false,
            ["dearomatize-on-load"] = true,
            ["smart-layout"] = true,
            ["showStereoFlags"] = showStereoFlags,
            ["carbonExplicitly"] = carbonExplicitly,
            ["showHydrogenLabels"] = showHydrogenLabels
        };
    }

    public static string BuildCanvasOptionsJson(string? styleText, out bool initialWhiteBackground)
    {
        var opts = BuildCanvasOptions(styleText, out initialWhiteBackground);
        return JsonHelper.Serialize(opts);
    }

    protected override void ClearResultBuffers()
    {
        ResultSmiles = null;
        ResultKet = null;
        ResultMolfile = null;
        ResultPngBytes = null;
        ResultUiViewportPngBytes = null;
        ResultBackground = "transparent";
        ResultKeymapProbeJson = null;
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

        var preparedStructure = KetcherResultHelper.PrepareInitialStructureForCanvas(initialStructure);
        var canvasOptionsJson = BuildCanvasOptionsJson(initialStyle, out var initialWhiteBg);
        var bgMode = initialWhiteBg ? "white" : "transparent";
        var bgLabel = initialWhiteBg ? "Background: White" : "Background: Transparent";

        var script = $@"
            currentBackground = '{bgMode}';
            var dot = document.getElementById('bg-dot'); if (dot) dot.className = 'bg-dot {bgMode}';
            var lbl = document.getElementById('bg-label'); if (lbl) lbl.innerText = '{bgLabel}';
            if (window.initEditor) {{
                window.initEditor('{WebView2HostHelper.EscapeJs(cellAddress)}', '{WebView2HostHelper.EscapeJs(preparedStructure)}', {canvasOptionsJson});
            }}
            var b = document.getElementById('btn-apply');
            if (b) b.innerText = '{WebView2HostHelper.EscapeJs(buttonText)}';
            var ind = document.getElementById('cell-indicator');
            if (ind) ind.innerText = '{WebView2HostHelper.EscapeJs(badgeText)}';
        ";
        if (AutoApplyAfterLoadForTest)
        {
            var toggleJs = ToggleWhiteBackgroundForTest ? "if (window.toggleBackground) window.toggleBackground();" : "";
            var openModalJs = OpenShortcutsModalForCaptureForTest ? "if (window.openShortcutsModal) window.openShortcutsModal();" : "";
            script += $@"
                (function() {{
                    var attempts = 0;
                    var iv = setInterval(function() {{
                        attempts++;
                        if (window.ketcher && window.ketcher.editor && window.ketcher.editor.render && window.ketcher.editor.render.paper) {{
                            clearInterval(iv);
                            setTimeout(function() {{
                                {toggleJs}
                                {KeymapProbeScriptForTest}
                                {openModalJs}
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
                    if (JsonHelper.DeserializeObject(msg) is Dictionary<string, object> dict)
                    {
                        var smilesStr = JsonHelper.GetString(dict, "smiles");
                        if (smilesStr != null)
                            ResultSmiles = smilesStr.Trim();
                        var ketStr = JsonHelper.GetString(dict, "ket");
                        if (ketStr != null)
                            ResultKet = ketStr;
                        var molStr = JsonHelper.GetString(dict, "molfile");
                        if (molStr != null)
                            ResultMolfile = molStr;
                        var bgStr = JsonHelper.GetString(dict, "background");
                        if (!string.IsNullOrWhiteSpace(bgStr))
                            ResultBackground = bgStr!.Trim();
                        var imgBase64 = JsonHelper.GetString(dict, "imageBase64");
                        if (!string.IsNullOrWhiteSpace(imgBase64))
                        {
                            try { ResultPngBytes = Convert.FromBase64String(imgBase64!); } catch { }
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
                catch (Exception ex)
                {
                    DiagnosticLog.Warn("KetcherForm", "Failed to process Ketcher apply payload: " + ex.Message);
                    DialogResult = DialogResult.Cancel;
                    Close();
                }
            }
            else if (msg.StartsWith("keymapProbe:", StringComparison.Ordinal))
            {
                ResultKeymapProbeJson = msg.Substring("keymapProbe:".Length);
            }
            else if (msg == "cancel")
            {
                DialogResult = DialogResult.Cancel;
                Close();
            }
        }
        catch (Exception ex)
        {
            DiagnosticLog.Warn("KetcherForm", "WebMessage error: " + ex.Message);
        }
    }
}
