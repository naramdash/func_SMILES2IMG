using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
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
    public bool AutoApplyAfterLoadForTest { get; set; }
    public bool ToggleWhiteBackgroundForTest { get; set; }
    public bool RunKeymapProbeForTest { get; set; }
    public bool OpenShortcutsModalForCaptureForTest { get; set; }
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
        if (_pooledInstance != null && !_pooledInstance.IsDisposed)
        {
            _pooledInstance.Reconfigure(cellAddress, initialStructure, initialStyle);
            return _pooledInstance;
        }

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
        var serializer = new System.Web.Script.Serialization.JavaScriptSerializer();
        return serializer.Serialize(opts);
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
            var probeJs = RunKeymapProbeForTest ? @"
                (function() {
                    try {
                        var res = {};
                        res.defaultMode = window.getKeymapMode ? window.getKeymapMode() : '';
                        res.defaultLabel = (document.getElementById('keymap-label') || {}).innerText || '';
                        // 1. Toggle ChemDraw -> Ketcher -> ChemDraw
                        window.toggleKeymapMode();
                        res.afterToggleToKetcher = window.getKeymapMode();
                        res.ketcherLabel = (document.getElementById('keymap-label') || {}).innerText || '';
                        // Ctrl+Shift+K should NOT show our ChemDraw Clean Up toast in Ketcher mode
                        var toastEl = document.getElementById('keymap-toast');
                        if (toastEl) toastEl.textContent = '';
                        window.dispatchEvent(new KeyboardEvent('keydown', { key: 'K', code: 'KeyK', ctrlKey: true, shiftKey: true, bubbles: true, cancelable: true }));
                        res.ketcherModeDidNotToastCleanup = !(toastEl && (toastEl.textContent || '').indexOf('Clean Up Structure') >= 0);

                        // Switch back to ChemDraw mode
                        window.toggleKeymapMode();
                        res.afterToggleBack = window.getKeymapMode();

                        // 2. Spacebar in ChemDraw mode selects all, then deselects
                        var ed = window.ketcher && window.ketcher.editor;
                        if (ed && ed.selection) ed.selection(null);
                        var evSpace1 = new KeyboardEvent('keydown', { key: ' ', code: 'Space', bubbles: true, cancelable: true });
                        window.dispatchEvent(evSpace1);
                        var sel1 = ed && ed.selection ? ed.selection() : null;
                        res.spaceSelectedCount = sel1 && sel1.atoms ? sel1.atoms.length : 0;
                        var evSpace2 = new KeyboardEvent('keydown', { key: ' ', code: 'Space', bubbles: true, cancelable: true });
                        window.dispatchEvent(evSpace2);
                        var sel2 = ed && ed.selection ? ed.selection() : null;
                        res.spaceAfterDeselectCount = sel2 && sel2.atoms ? sel2.atoms.length : 0;

                        // 3. Ctrl+Shift+K in ChemDraw mode triggers Clean Up Structure
                        if (toastEl) toastEl.textContent = '';
                        var evClean = new KeyboardEvent('keydown', { key: 'K', code: 'KeyK', ctrlKey: true, shiftKey: true, bubbles: true, cancelable: true });
                        window.dispatchEvent(evClean);
                        res.ctrlShiftKPrevented = !!evClean.defaultPrevented;
                        res.ctrlShiftKToast = toastEl ? (toastEl.textContent || '') : '';

                        // 4. '?' opens offline shortcuts modal and Esc closes modal without closing editor
                        var evHelp = new KeyboardEvent('keydown', { key: '?', shiftKey: true, bubbles: true, cancelable: true });
                        window.dispatchEvent(evHelp);
                        res.modalOpenedByQuestion = !!window.isShortcutsModalOpen();
                        var evEscModal = new KeyboardEvent('keydown', { key: 'Escape', code: 'Escape', bubbles: true, cancelable: true });
                        window.dispatchEvent(evEscModal);
                        res.modalClosedByEsc = !window.isShortcutsModalOpen();

                        // 5. Typing guard: inside a focused text <input>, Space / ? / Ctrl+Shift+K are NOT intercepted
                        var inp = document.createElement('input');
                        inp.type = 'text';
                        document.body.appendChild(inp);
                        inp.focus();
                        var evInSpace = new KeyboardEvent('keydown', { key: ' ', code: 'Space', bubbles: true, cancelable: true });
                        inp.dispatchEvent(evInSpace);
                        var evInHelp = new KeyboardEvent('keydown', { key: '?', shiftKey: true, bubbles: true, cancelable: true });
                        inp.dispatchEvent(evInHelp);
                        var evInClean = new KeyboardEvent('keydown', { key: 'K', code: 'KeyK', ctrlKey: true, shiftKey: true, bubbles: true, cancelable: true });
                        inp.dispatchEvent(evInClean);
                        res.inputGuardProtected = !evInSpace.defaultPrevented && !evInHelp.defaultPrevented && !evInClean.defaultPrevented && !window.isShortcutsModalOpen();
                        inp.remove();

                        if (window.chrome && window.chrome.webview) {
                            window.chrome.webview.postMessage('keymapProbe:' + JSON.stringify(res));
                        }
                    } catch (err) {
                        if (window.chrome && window.chrome.webview) {
                            window.chrome.webview.postMessage('keymapProbe:' + JSON.stringify({ error: String(err) }));
                        }
                    }
                })();
            " : "";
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
                                {probeJs}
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
        catch { }
    }
}
