using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using System.Windows.Forms;
using Smiles2Img.Rendering;

namespace Smiles2Img.UI;

public sealed partial class StyleEditorDialog
{
    public static StyleEditorResult? ShowModal(StyleEditorRequest request, IntPtr ownerHwnd)
    {
        using var dlg = new StyleEditorDialog(request);
        var dr = DialogHelper.ShowModalDialog(dlg, ownerHwnd);
        return dr == DialogResult.OK ? dlg.Result : null;
    }

    /// <summary>Helpers for automated WinForms E2E tests.</summary>
    public void SelectPresetForTest(StylePresetId preset) => ApplyPresetFromUi(preset);
    public void SetStereoForTest(bool enabled) => _chkStereo.Checked = enabled;
    public void SetHighlightForTest(string highlight) => _txtHighlight.Text = highlight;
    public void InsertHighlightMotifForTest(string query) => AppendHighlightMotif(query);
    public void ApplyAlignmentScaffoldForTest(string smiles) => ApplyAlignmentScaffold(smiles);
    public void UseHighlightForAlignForTest() => UseHighlightAsAlignmentScaffold();
    public void SimulateAtomClickForTest(int atomIndex) => OnCanvasAtomClicked(atomIndex);
    public void SimulateRingDoubleClickForTest(int atomIndex, bool additive = false) => OnCanvasAtomDoubleClicked(atomIndex, additive);
    public void SimulateMarqueeSelectForTest(IEnumerable<int> atomIndices, bool additive = false)
        => OnCanvasAtomsMarqueeSelected(atomIndices.ToList(), additive);

    private void OnCanvasAtomClicked(int atomIndex)
    {
        if (_previewMap == null) return;
        if (!_interactiveSelectedAtoms.Remove(atomIndex))
            _interactiveSelectedAtoms.Add(atomIndex);
        ApplyInteractiveAtomSelection();
    }

    private void OnCanvasAtomDoubleClicked(int atomIndex, bool additive)
    {
        if (_previewMap == null) return;
        var ringAtoms = _previewMap.GetSmallestRingForAtom(atomIndex);
        if (ringAtoms.Length == 0) return;

        if (additive)
        {
            foreach (var a in ringAtoms) _interactiveSelectedAtoms.Add(a);
        }
        else if (ringAtoms.All(a => _interactiveSelectedAtoms.Contains(a)) && _interactiveSelectedAtoms.Count == ringAtoms.Length)
        {
            _interactiveSelectedAtoms.Clear();
        }
        else
        {
            _interactiveSelectedAtoms = new HashSet<int>(ringAtoms);
        }
        ApplyInteractiveAtomSelection();
    }

    private void OnCanvasAtomsMarqueeSelected(List<int> hitAtoms, bool additive)
    {
        if (_previewMap == null || hitAtoms.Count == 0) return;
        if (!additive)
            _interactiveSelectedAtoms.Clear();
        foreach (var a in hitAtoms)
            _interactiveSelectedAtoms.Add(a);
        ApplyInteractiveAtomSelection();
    }

    private void ApplyInteractiveAtomSelection()
    {
        if (_previewMap == null) return;
        var query = _previewMap.ExtractHighlightQuery(_interactiveSelectedAtoms);
        _preserveInteractiveSelectionOnNextRender = true;
        _selectionFromCanvas = true;
        try
        {
            if (!string.Equals(_txtHighlight.Text.Trim(), query, StringComparison.Ordinal))
                _txtHighlight.Text = query;
            else
                EnqueuePreviewRender();
        }
        finally
        {
            _selectionFromCanvas = false;
        }
    }

    private void AppendHighlightMotif(string query)
    {
        if (string.IsNullOrWhiteSpace(query)) return;
        var token = query.Trim();
        var current = _txtHighlight.Text.Trim();
        if (string.IsNullOrEmpty(current))
        {
            _txtHighlight.Text = token;
            return;
        }

        var existing = current.Split([' '], StringSplitOptions.RemoveEmptyEntries);
        foreach (var part in existing)
        {
            if (string.Equals(part, token, StringComparison.Ordinal))
                return;
        }
        _txtHighlight.Text = current + " " + token;
    }

    private void ApplyAlignmentScaffold(string smiles)
    {
        if (string.IsNullOrWhiteSpace(smiles)) return;
        _txtAlign.Text = smiles.Trim();
    }

    private void UseHighlightAsAlignmentScaffold()
    {
        var first = GetSingleHighlightToken();
        if (!string.IsNullOrEmpty(first))
            _txtAlign.Text = first!;
    }

    private string? GetSingleHighlightToken()
    {
        var hl = _txtHighlight.Text.Trim();
        if (string.IsNullOrWhiteSpace(hl)) return null;
        var parts = hl.Split([' '], StringSplitOptions.RemoveEmptyEntries);
        return parts.Length == 1 ? parts[0] : null;
    }

    private void UpdateQueryActionButtons()
    {
        _btnClearHighlight.Enabled = !string.IsNullOrWhiteSpace(_txtHighlight.Text);
        _btnClearAlign.Enabled = !string.IsNullOrWhiteSpace(_txtAlign.Text);
        _btnUseHighlightForAlign.Enabled = GetSingleHighlightToken() != null;
    }

    private void SetBackdrop(PreviewBackdrop backdrop)
    {
        _previewCanvas.Backdrop = backdrop;
        foreach (var btn in new[] { _btnCanvasChecker, _btnCanvasWhite, _btnCanvasDark })
            btn.Checked = (PreviewBackdrop)btn.Tag == backdrop;
    }

    private void AutoSelectBackdropForOptions()
    {
        if (_userPickedBackdrop) return;
        if (_currentOptions.Theme is ColorTheme.Dark or ColorTheme.DarkMono)
            SetBackdrop(PreviewBackdrop.DarkNavy);
        else
            SetBackdrop(PreviewBackdrop.Checkerboard);
    }

    private void UpdatePreserveCheckboxState()
    {
        bool isMulti = _rbScopeAll.Checked || _request.IsMultiSelection;
        _chkPreservePerItem.Enabled = isMulti;
        _chkPreservePerItem.Checked = isMulti;
    }

    private void ApplyPresetFromUi(StylePresetId preset)
    {
        _suppressEvents = true;
        RenderOptions.ApplyPresetTo(_currentOptions, preset, resetBackground: true);
        SyncControlsFromOptions();
        _txtStyle.Text = _currentOptions.ToMinimalStyleString();
        _btnApply.Enabled = true;
        AutoSelectBackdropForOptions();
        _suppressEvents = false;
        EnqueuePreviewRender();
    }

    private void ResetToDefault()
    {
        _suppressEvents = true;
        _currentOptions = new RenderOptions();
        _interactiveSelectedAtoms.Clear();
        _preserveInteractiveSelectionOnNextRender = false;
        _txtStyle.Text = "";
        _txtHighlight.Text = "";
        _userPickedBackdrop = false;
        SyncControlsFromOptions();
        UpdateQueryActionButtons();
        AutoSelectBackdropForOptions();
        _btnApply.Enabled = true;
        _suppressEvents = false;
        EnqueuePreviewRender();
    }

    private void OnThemeChanged()
    {
        if (_suppressEvents) return;
        var newTheme = _cmbTheme.SelectedIndex switch
        {
            1 => ColorTheme.Bw,
            2 => ColorTheme.Dark,
            3 => ColorTheme.DarkMono,
            _ => ColorTheme.Color
        };
        if (newTheme != _currentOptions.Theme)
        {
            _currentOptions.Theme = newTheme;
            _currentOptions.BaseColor = newTheme is ColorTheme.Dark or ColorTheme.DarkMono ? "white" : null;
        }
        CommitFromControls();
    }

    private void OnWeightChanged()
    {
        if (_suppressEvents) return;
        double weight = _trkWeight.Value / 10.0;
        _currentOptions.RelativeThickness = Math.Abs(weight - RenderOptions.DefaultRelativeThickness) < 1e-6 ? null : weight;
        CommitFromControls();
    }

    private void OnCarbonChanged()
    {
        if (_suppressEvents) return;
        _currentOptions.CarbonMode = _cmbCarbon.SelectedIndex switch
        {
            1 => CarbonLabelMode.Skeletal,
            2 => CarbonLabelMode.Methyl,
            3 => CarbonLabelMode.All,
            _ => _currentOptions.Preset == StylePresetId.Patent ? CarbonLabelMode.Skeletal : (CarbonLabelMode?)null
        };
        CommitFromControls();
    }

    private void OnLabelsChanged()
    {
        if (_suppressEvents) return;
        _currentOptions.StereoLabels = _chkStereo.Checked;
        _currentOptions.AtomNumbers = _chkAtomNum.Checked;
        _currentOptions.UnfoldHydrogens = _chkHydrogens.Checked;
        _currentOptions.EnhancedStereo = _chkAbs.Checked;
        CommitFromControls();
    }

    private void OnSpacingChanged()
    {
        if (_suppressEvents) return;
        _currentOptions.BondSpacingPercent = _trkSpacing.Value;
        CommitFromControls();
    }

    private void OnSizeChanged()
    {
        if (_suppressEvents) return;
        _currentOptions.BondLength = _trkSize.Value == (int)RenderOptions.DefaultBondLength ? null : _trkSize.Value;
        CommitFromControls();
    }

    private void OnMarginChanged()
    {
        if (_suppressEvents) return;
        _currentOptions.MarginPx = _trkMargin.Value == RenderOptions.DefaultMarginPx ? null : _trkMargin.Value;
        CommitFromControls();
    }

    private void OnRotationChanged()
    {
        if (_suppressEvents) return;
        _currentOptions.Transform = _trkRot.Value == 0 ? null : "rot" + _trkRot.Value.ToString(CultureInfo.InvariantCulture);
        CommitFromControls();
    }

    private void OnAlignChanged()
    {
        if (_suppressEvents) return;
        _currentOptions.AlignScaffold = string.IsNullOrWhiteSpace(_txtAlign.Text) ? null : _txtAlign.Text.Trim();
        CommitFromControls();
    }

    private void CommitFromControls()
    {
        _suppressEvents = true;
        UpdateValueLabels();
        UpdatePresetButtonHighlights();
        SyncColorSwatches();
        _txtStyle.Text = _currentOptions.ToMinimalStyleString();
        _btnApply.Enabled = true;
        AutoSelectBackdropForOptions();
        _suppressEvents = false;
        SchedulePreviewRender();
    }

    private void OnStyleTextEdited()
    {
        if (_suppressEvents) return;

        var styleText = _txtStyle.Text.Trim();
        var hlText = _txtHighlight.Text.Trim();
        if (RenderOptions.TryParse(styleText, hlText, out var parsed, out var err))
        {
            _currentOptions = parsed;
            _btnApply.Enabled = true;
            _suppressEvents = true;
            SyncControlsFromOptions();
            UpdateQueryActionButtons();
            AutoSelectBackdropForOptions();
            _suppressEvents = false;
            SchedulePreviewRender();
        }
        else
        {
            _btnApply.Enabled = false;
            _lblMeta.ForeColor = Color.FromArgb(185, 28, 28);
            _lblMeta.Text = "Syntax error: " + (err ?? "Invalid style token");
        }
    }

    private void SyncControlsFromOptions()
    {
        _cmbTheme.SelectedIndex = _currentOptions.Theme switch
        {
            ColorTheme.Bw => 1,
            ColorTheme.Dark => 2,
            ColorTheme.DarkMono => 3,
            _ => 0
        };

        bool isTrans = string.IsNullOrWhiteSpace(_currentOptions.Background) ||
                       string.Equals(_currentOptions.Background, "transparent", StringComparison.OrdinalIgnoreCase);
        _chkBgTrans.Checked = isTrans;

        int wVal = (int)Math.Round(_currentOptions.EffectiveThickness * 10.0);
        _trkWeight.Value = Math.Max(_trkWeight.Minimum, Math.Min(_trkWeight.Maximum, wVal));

        _cmbCarbon.SelectedIndex = _currentOptions.CarbonMode switch
        {
            CarbonLabelMode.Skeletal => 1,
            CarbonLabelMode.Methyl => 2,
            CarbonLabelMode.All => 3,
            _ => 0
        };

        _chkStereo.Checked = _currentOptions.StereoLabels;
        _chkAtomNum.Checked = _currentOptions.AtomNumbers;
        _chkHydrogens.Checked = _currentOptions.UnfoldHydrogens;
        _chkAbs.Checked = _currentOptions.EnhancedStereo;

        int spcVal = (int)Math.Round(_currentOptions.EffectiveBondSpacingPercent);
        _trkSpacing.Value = Math.Max(_trkSpacing.Minimum, Math.Min(_trkSpacing.Maximum, spcVal));

        int sizeVal = (int)Math.Round(_currentOptions.EffectiveBondLength);
        _trkSize.Value = Math.Max(_trkSize.Minimum, Math.Min(_trkSize.Maximum, sizeVal));

        int mrgVal = _currentOptions.EffectiveMarginPx;
        _trkMargin.Value = Math.Max(_trkMargin.Minimum, Math.Min(_trkMargin.Maximum, mrgVal));

        int rotDeg = (int)Math.Round(RenderOptions.ParseRotationDegrees(_currentOptions.Transform));
        while (rotDeg > 180) rotDeg -= 360;
        while (rotDeg < -180) rotDeg += 360;
        _trkRot.Value = Math.Max(_trkRot.Minimum, Math.Min(_trkRot.Maximum, rotDeg));

        if (!string.Equals(_txtAlign.Text.Trim(), _currentOptions.AlignScaffold ?? "", StringComparison.Ordinal))
            _txtAlign.Text = _currentOptions.AlignScaffold ?? "";

        UpdateValueLabels();
        UpdatePresetButtonHighlights();
        SyncColorSwatches();
    }

    private void UpdateValueLabels()
    {
        double w = _currentOptions.EffectiveThickness;
        string wSuffix = Math.Abs(w - 1.0) < 1e-6 ? " (thin)"
            : Math.Abs(w - 1.5) < 1e-6 ? " (norm)"
            : Math.Abs(w - 2.0) < 1e-6 ? " (bold)"
            : "";
        _lblWeightVal.Text = w.ToString("0.##", CultureInfo.InvariantCulture) + wSuffix;
        _lblSpacingVal.Text = $"{_currentOptions.EffectiveBondSpacingPercent:0}%";
        _lblSizeVal.Text = $"{_currentOptions.EffectiveBondLength:0} px";
        _lblMarginVal.Text = $"{_currentOptions.EffectiveMarginPx} px";
        var rotDeg = RenderOptions.ParseRotationDegrees(_currentOptions.Transform);
        _lblRotVal.Text = rotDeg.ToString("0.##", CultureInfo.InvariantCulture) + "°";
    }

    private void UpdatePresetButtonHighlights()
    {
        foreach (var kv in _presetButtons)
            kv.Value.Checked = kv.Key == _currentOptions.Preset;
    }

    private bool HasCustomInkColor()
    {
        var spec = _currentOptions.BaseColor?.Trim();
        if (string.IsNullOrEmpty(spec)) return false;
        if (_currentOptions.Theme is ColorTheme.Dark or ColorTheme.DarkMono &&
            string.Equals(spec, "white", StringComparison.OrdinalIgnoreCase))
            return false;
        return true;
    }

    private void SyncColorSwatches()
    {
        if (_chkBgTrans.Checked || !TryParseColor(_currentOptions.Background, out var bgCol))
            _btnBgPick.SetSwatch(Color.White, "Pick Color...", showTransparentPattern: true);
        else
            _btnBgPick.SetSwatch(bgCol, _currentOptions.Background!.Trim());

        bool isDarkTheme = _currentOptions.Theme is ColorTheme.Dark or ColorTheme.DarkMono;
        bool customInk = HasCustomInkColor();
        if (customInk && TryParseColor(_currentOptions.BaseColor, out var inkCol))
            _btnInkPick.SetSwatch(inkCol, _currentOptions.BaseColor!.Trim());
        else
            _btnInkPick.SetSwatch(isDarkTheme ? Color.White : Color.FromArgb(15, 23, 42), isDarkTheme ? "Auto (White)" : "Auto (Theme)");
        _btnInkReset.Enabled = customInk;

        bool customHl = false;
        if (!string.IsNullOrWhiteSpace(_currentOptions.HighlightColor) &&
            TryParseColor(_currentOptions.HighlightColor, out var hlCol))
        {
            customHl = true;
            _btnHlColorPick.SetSwatch(hlCol, _currentOptions.HighlightColor!.Trim());
        }
        else
        {
            _btnHlColorPick.SetSwatch(Color.FromArgb(235, 46, 46), "Default Red");
        }
        _btnHlColorReset.Enabled = customHl;
    }

    private static bool TryParseColor(string? colorSpec, out Color color)
    {
        if (!string.IsNullOrWhiteSpace(colorSpec) &&
            !string.Equals(colorSpec, "transparent", StringComparison.OrdinalIgnoreCase) &&
            ColorHelper.TryGetRgb(colorSpec, out var r, out var g, out var b))
        {
            color = Color.FromArgb((int)Math.Round(r * 255), (int)Math.Round(g * 255), (int)Math.Round(b * 255));
            return true;
        }
        color = Color.Empty;
        return false;
    }

    private void PickColorFor(string? currentSpec, Color fallback, Action<string> onPicked)
    {
        using var cd = new ColorDialog { FullOpen = true, Color = fallback };
        if (TryParseColor(currentSpec, out var existing))
            cd.Color = existing;

        if (cd.ShowDialog(this) == DialogResult.OK)
        {
            var hex = $"#{cd.Color.R:x2}{cd.Color.G:x2}{cd.Color.B:x2}";
            onPicked(hex);
        }
    }

    private void SchedulePreviewRender()
    {
        _debounceTimer.Stop();
        _debounceTimer.Start();
    }

    private void EnqueuePreviewRender()
    {
        if (_disposing) return;
        var style = _txtStyle.Text.Trim();
        var hl = _txtHighlight.Text.Trim();
        lock (_renderLock)
        {
            _renderRequestSeq++;
            _pendingJob = (_renderRequestSeq, style, hl);
        }
        _renderSignal.Set();
    }

    private void PreviewWorkerLoop()
    {
        while (!_disposing)
        {
            _renderSignal.WaitOne(250);
            if (_disposing) break;

            (long Seq, string Style, string Highlight)? job;
            lock (_renderLock)
            {
                job = _pendingJob;
                _pendingJob = null;
            }
            if (job == null) continue;

            RenderPreviewJob(job.Value.Seq, job.Value.Style, job.Value.Highlight);
        }
    }

    private void RenderPreviewJob(long seq, string styleText, string highlightText)
    {
        Image? img = null;
        InteractivePreviewMap? map = null;
        string metaText;
        bool isError = false;
        int imgW = 0, imgH = 0;

        try
        {
            if (!RenderOptions.TryParse(styleText, highlightText, out var opts, out var err))
            {
                metaText = "Syntax error: " + (err ?? "Invalid style");
                isError = true;
            }
            else if (MoleculeRenderer.TryRenderInteractivePreview(_previewStructure, opts, out var pngBytes, out map, out var renderErr) &&
                     pngBytes != null && pngBytes.Length > 0)
            {
                using var ms = new MemoryStream(pngBytes);
                using var raw = Image.FromStream(ms);
                img = new Bitmap(raw);
                imgW = img.Width;
                imgH = img.Height;
                metaText = $"{imgW} × {imgH} px  ·  Bond {opts.EffectiveBondLength:0} px  ·  Weight {opts.EffectiveThickness:0.##}  ·  Spacing {opts.EffectiveBondSpacingPercent:0}%";
            }
            else
            {
                metaText = !string.IsNullOrWhiteSpace(renderErr)
                    ? renderErr!
                    : "Unable to render preview for this structure or SMARTS query.";
                isError = true;
            }
        }
        catch (Exception ex)
        {
            metaText = ex.Message;
            isError = true;
        }

        if (_disposing || !IsHandleCreated)
        {
            img?.Dispose();
            return;
        }

        try
        {
            BeginInvoke((Action)(() =>
            {
                if (_disposing || seq != Interlocked.Read(ref _renderRequestSeq))
                {
                    img?.Dispose();
                    return;
                }

                if (img != null)
                {
                    _hasValidPreview = true;
                    _btnApply.Enabled = true;
                    _previewMap = map;
                    if (!_preserveInteractiveSelectionOnNextRender)
                    {
                        _interactiveSelectedAtoms = map != null
                            ? new HashSet<int>(map.HighlightedAtoms)
                            : new HashSet<int>();
                    }
                    _lblPreviewHint.Text = map != null
                        ? "Click atom, double-click ring, or drag box to highlight (Shift+drag adds)"
                        : "Use Motifs or the Substructure Highlight box for reaction formulas.";
                    _previewCanvas.SetPreviewImage(img, map);
                    _lblMeta.ForeColor = SystemColors.GrayText;
                    _lblMeta.Text = metaText;
                    Interlocked.Exchange(ref _completedRenderSeq, seq);
                }
                else
                {
                    _hasValidPreview = false;
                    _btnApply.Enabled = false;
                    _previewMap = null;
                    _previewCanvas.SetPreviewImage(null, null, isError ? metaText : null);
                    _lblMeta.ForeColor = Color.FromArgb(185, 28, 28);
                    _lblMeta.Text = metaText;
                    Interlocked.Exchange(ref _completedRenderSeq, seq);
                }
            }));
        }
        catch
        {
            img?.Dispose();
        }
    }

    private void CommitAndClose()
    {
        var styleText = _txtStyle.Text.Trim();
        var hlText = _txtHighlight.Text.Trim();
        if (!RenderOptions.TryParse(styleText, hlText, out var parsed, out var err))
        {
            _btnApply.Enabled = false;
            _lblMeta.ForeColor = Color.FromArgb(185, 28, 28);
            _lblMeta.Text = "Syntax error: " + (err ?? "Invalid style");
            return;
        }

        if (!_hasValidPreview || _debounceTimer.Enabled)
        {
            if (!MoleculeRenderer.TryRenderStructure(_previewStructure, parsed, out var checkPng, out _, out _, out var renderErr) ||
                checkPng == null || checkPng.Length == 0)
            {
                _hasValidPreview = false;
                _btnApply.Enabled = false;
                _lblMeta.ForeColor = Color.FromArgb(185, 28, 28);
                _lblMeta.Text = !string.IsNullOrWhiteSpace(renderErr)
                    ? renderErr!
                    : "Unable to render preview for this structure or SMARTS query.";
                return;
            }
        }

        Result = new StyleEditorResult
        {
            Style = parsed.ToMinimalStyleString(),
            Highlight = hlText,
            HighlightModified = !string.Equals(hlText, _initialHighlightText, StringComparison.Ordinal),
            ApplyToAll = _rbScopeAll.Checked,
            PreservePerItemGeometry = _chkPreservePerItem.Enabled && _chkPreservePerItem.Checked
        };
        DialogResult = DialogResult.OK;
        Close();
    }

    protected override void OnFormClosed(FormClosedEventArgs e)
    {
        _disposing = true;
        try { _debounceTimer.Stop(); _debounceTimer.Dispose(); } catch { }
        try { _renderSignal.Set(); } catch { }
        try { _renderThread.Join(1500); } catch { }
        try { _renderSignal.Dispose(); } catch { }
        try { _motifsMenu.Dispose(); } catch { }
        try { _scaffoldsMenu.Dispose(); } catch { }
        try { _toolTip.Dispose(); } catch { }
        foreach (var f in _ownedFonts)
        {
            try { f.Dispose(); } catch { }
        }
        _ownedFonts.Clear();
        base.OnFormClosed(e);
    }
}
