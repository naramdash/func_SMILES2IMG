using System;
using System.Windows.Forms;
using Smiles2Img.Rendering;
using Smiles2Img.Network;
using Smiles2Img.Editors;
using Smiles2Img.UI;
using Smiles2Img.Office;
using MSWord = Microsoft.Office.Interop.Word;

namespace Smiles2Img.Word;

public static partial class WordStructureManager
{
    private static bool _isDoubleClickHandling;

    private static string? CleanWordText(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return null;
        var cleaned = raw!.Trim(' ', '\t', '\r', '\n', '\v', '\f', '\a');
        return string.IsNullOrWhiteSpace(cleaned) ? null : cleaned;
    }

    private static void LockShapeAspectRatio(MSWord.InlineShape shape)
    {
        try { ((dynamic)shape).LockAspectRatio = -1; } catch { }
    }

    private static void LockShapeAspectRatio(MSWord.Shape shape)
    {
        try { ((dynamic)shape).LockAspectRatio = -1; } catch { }
    }

    private static void LockShapeAspectRatio(object shape)
    {
        if (shape is MSWord.InlineShape inlineShape)
            LockShapeAspectRatio(inlineShape);
        else if (shape is MSWord.Shape floatShape)
            LockShapeAspectRatio(floatShape);
    }

    private static bool TryGetSelectedGraphic(
        MSWord.Selection? sel,
        out MSWord.InlineShape? inlineShape,
        out MSWord.Shape? floatShape,
        out string? altText,
        out string? title)
    {
        inlineShape = null;
        floatShape = null;
        altText = null;
        title = null;
        if (sel == null) return false;

        if (sel.InlineShapes.Count > 0)
        {
            inlineShape = sel.InlineShapes[1];
            altText = inlineShape.AlternativeText;
            title = inlineShape.Title;
            return true;
        }

        if (sel.ShapeRange.Count > 0)
        {
            floatShape = sel.ShapeRange[1];
            altText = floatShape.AlternativeText;
            title = floatShape.Title;
            return true;
        }

        return false;
    }

    private static bool TryOpenGraphicForDoubleClick(MSWord.Application app, string? altText, string? title)
    {
        if (StructureMetadata.IsMolstar(altText, title))
        {
            EditSelectedMolstar(app);
            return true;
        }
        if (!string.IsNullOrEmpty(ExtractStructure(altText, title)))
        {
            EditSelectedMolecule(app);
            return true;
        }
        return false;
    }

    public static void InsertMolecule(MSWord.Application app)
    {
        try
        {
            if (TryGetSelectedGraphic(app.Selection, out _, out _, out var altText, out var title) &&
                TryOpenGraphicForDoubleClick(app, altText, title))
            {
                return;
            }

            if (app.Documents.Count == 0)
            {
                app.Documents.Add();
            }

            GetSelectionTexts(app, out _, out _, out var selText);
            var initialStructure = KetcherResultHelper.ExtractPreloadForKetcher(selText);
            using var form = KetcherForm.Rent("Word", initialStructure);
            var result = DialogHelper.ShowModalDialog(form, GetHwnd(app));

            if (result == DialogResult.OK && (!string.IsNullOrWhiteSpace(form.ResultKet) || !string.IsNullOrWhiteSpace(form.ResultSmiles)))
            {
                var ket = form.ResultKet;
                var smiles = form.ResultSmiles?.Trim() ?? "";
                var pngBytes = KetcherResultHelper.ResolvePngBytes(form, ket, smiles);
                if (pngBytes == null) return;
                InsertMoleculeAsPicture(app, ket, smiles, pngBytes);
            }
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while inserting molecule:\n" + ex.Message, GetHwnd(app));
        }
    }

    public static void EditSelectedMolecule(MSWord.Application app)
    {
        try
        {
            TryGetSelectedGraphic(app.Selection, out var targetInline, out var targetShape, out var altText, out var title);
            if (StructureMetadata.IsMolstar(altText, title))
            {
                EditSelectedMolstar(app);
                return;
            }

            var currentStructure = ExtractStructure(altText, title);
            if (string.IsNullOrEmpty(currentStructure))
            {
                DialogHelper.ShowInfo(
                    "No molecular structure image selected.\nPlease select a molecular structure picture first.",
                    GetHwnd(app));
                return;
            }

            var existingStyle = StructureMetadata.ExtractStyle(title, altText);
            var existingHighlight = StructureMetadata.ExtractHighlight(title, altText);

            using var form = KetcherForm.Rent("Word", currentStructure ?? "", existingStyle);
            var result = DialogHelper.ShowModalDialog(form, GetHwnd(app));

            if (result == DialogResult.OK && (!string.IsNullOrWhiteSpace(form.ResultKet) || !string.IsNullOrWhiteSpace(form.ResultSmiles)))
            {
                var newKet = form.ResultKet;
                var newSmiles = form.ResultSmiles?.Trim() ?? "";
                var newPngBytes = KetcherResultHelper.ResolvePngBytesWithPreservedStyle(
                    form, newKet, newSmiles, existingStyle, existingHighlight, out var effectiveStyle);
                if (newPngBytes == null) return;

                if (targetInline != null)
                {
                    ReplaceInlineShape(targetInline, newKet, newSmiles, newPngBytes, selectNew: true, style: effectiveStyle, highlight: existingHighlight);
                }
                else if (targetShape != null)
                {
                    ReplaceShape(targetShape, newKet, newSmiles, newPngBytes, selectNew: true, style: effectiveStyle, highlight: existingHighlight);
                }
            }
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while editing molecule:\n" + ex.Message, GetHwnd(app));
        }
    }

    public static void OnWindowBeforeDoubleClick(MSWord.Selection sel, ref bool cancel)
    {
        if (_isDoubleClickHandling) return;
        _isDoubleClickHandling = true;
        try
        {
            if (TryGetSelectedGraphic(sel, out _, out _, out var altText, out var title) &&
                TryOpenGraphicForDoubleClick(sel.Application, altText, title))
            {
                cancel = true;
            }
        }
        catch { }
        finally
        {
            _isDoubleClickHandling = false;
        }
    }

    /// <summary>
    /// Performs a non-modal selection check inside WH_MOUSE for floating Word shapes and 3D models,
    /// returning a deferred UI action to execute outside the hook callback.
    /// </summary>
    public static Action? TryPrepareFloatingDoubleClickAction(MSWord.Application app)
    {
        if (_isDoubleClickHandling) return null;
        try
        {
            var sel = app.Selection;
            if (TryGetSelectedGraphic(sel, out var inlineShape, out _, out var altText, out var title) &&
                inlineShape == null &&
                (StructureMetadata.IsMolstar(altText, title) || !string.IsNullOrEmpty(ExtractStructure(altText, title))))
            {
                return () =>
                {
                    if (_isDoubleClickHandling) return;
                    _isDoubleClickHandling = true;
                    try
                    {
                        TryOpenGraphicForDoubleClick(app, altText, title);
                    }
                    finally
                    {
                        _isDoubleClickHandling = false;
                    }
                };
            }
        }
        catch { }
        return null;
    }

    /// <summary>
    /// Resolves the InlineShapes target and insertion range, anchoring to the container paragraph
    /// when a floating Shape or Text Box is currently selected.
    /// </summary>

    internal static (MSWord.InlineShapes InlineShapes, MSWord.Range Range) ResolveInsertTarget(MSWord.Application app)
    {
        var sel = app.Selection;
        if (sel.Type == MSWord.WdSelectionType.wdSelectionShape && sel.ShapeRange.Count > 0)
        {
            var anchor = sel.ShapeRange[1].Anchor;
            return (anchor.InlineShapes, anchor);
        }
        return (sel.InlineShapes, sel.Range);
    }

    private static void InsertMoleculeAsPicture(MSWord.Application app, string? ket, string smiles, byte[] pngBytes)
    {
        TempFileScope.WithTempFile(pngBytes, "structure", "png", tempFile =>
        {
            var (inlineShapes, _) = ResolveInsertTarget(app);
            var shape = inlineShapes.AddPicture(
                FileName: tempFile,
                LinkToFile: false,
                SaveWithDocument: true);

            shape.AlternativeText = StructureMetadata.FormatAlternativeText(ket, smiles);
            shape.Title = StructureMetadata.FormatTitle(smiles);
            LockShapeAspectRatio(shape);
        });
    }

    private static void ReplaceInlineShape(
        MSWord.InlineShape oldShape,
        string? newKet,
        string newSmiles,
        byte[] pngBytes,
        bool selectNew = true,
        string? style = null,
        string? highlight = null)
    {
        TempFileScope.WithTempFile(pngBytes, "structure", "png", tempFile =>
        {
            var oldWidth = oldShape.Width;
            var range = oldShape.Range;

            var newShape = range.InlineShapes.AddPicture(
                FileName: tempFile,
                LinkToFile: false,
                SaveWithDocument: true);

            oldShape.Delete();

            var (_, height) = ImageBoundsHelper.GetScaledDimensions(pngBytes, oldWidth, oldWidth, minWidth: oldWidth, maxWidth: oldWidth);
            newShape.Width = oldWidth;
            newShape.Height = height;
            newShape.AlternativeText = StructureMetadata.FormatAlternativeText(newKet, newSmiles);
            newShape.Title = StructureMetadata.FormatTitleWithStyle(newSmiles, style, highlight);
            LockShapeAspectRatio(newShape);
            if (selectNew)
                try { newShape.Select(); } catch { }
        });
    }

    private static void ReplaceShape(
        MSWord.Shape oldShape,
        string? newKet,
        string newSmiles,
        byte[] pngBytes,
        bool selectNew = true,
        string? style = null,
        string? highlight = null)
    {
        TempFileScope.WithTempFile(pngBytes, "structure", "png", tempFile =>
        {
            var doc = (MSWord.Document)oldShape.Parent;
            var (left, top, newWidth, newHeight) = ImageBoundsHelper.FitReplacementBounds(
                oldShape.Left, oldShape.Top, oldShape.Width, oldShape.Height, pngBytes);

            // Add-Then-Configure-Then-Delete: never lose the user's original shape if AddPicture fails.
            var newShape = doc.Shapes.AddPicture(
                FileName: tempFile,
                LinkToFile: false,
                SaveWithDocument: true,
                Left: left,
                Top: top,
                Width: newWidth,
                Height: newHeight);

            newShape.AlternativeText = StructureMetadata.FormatAlternativeText(newKet, newSmiles);
            newShape.Title = StructureMetadata.FormatTitleWithStyle(newSmiles, style, highlight);
            LockShapeAspectRatio(newShape);
            try { oldShape.Delete(); } catch { }
            if (selectNew)
                try { newShape.Select(); } catch { }
        });
    }

    public static string? ExtractStructure(params string?[] texts) =>
        StructureMetadata.ExtractStructure(texts);

    public static string? ExtractSmiles(params string?[] texts) =>
        StructureMetadata.ExtractSmiles(texts);

    private static void GetSelectionTexts(MSWord.Application app, out string? altText, out string? title, out string? selectedText)
    {
        altText = null;
        title = null;
        selectedText = null;

        try
        {
            var sel = app.Selection;
            if (sel == null) return;

            if (TryGetSelectedGraphic(sel, out var inlineShape, out var shape, out altText, out title))
            {
                if (inlineShape != null || shape == null)
                    return;

                if (sel.Start != sel.End && !string.IsNullOrWhiteSpace(sel.Text))
                {
                    selectedText = CleanWordText(sel.Text);
                }
                else if (string.IsNullOrEmpty(ExtractStructure(altText, title)) &&
                         string.IsNullOrEmpty(ExtractSmiles(title, altText)))
                {
                    try
                    {
                        if (shape.TextFrame.HasText != 0)
                            selectedText = CleanWordText(shape.TextFrame.TextRange.Text);
                    }
                    catch { }
                }
                return;
            }

            if (sel.Start != sel.End && !string.IsNullOrWhiteSpace(sel.Text))
            {
                selectedText = CleanWordText(sel.Text);
            }
        }
        catch { }
    }

    public static void CopySelectedMoleculeSmiles(MSWord.Application app)
    {
        GetSelectionTexts(app, out var altText, out var title, out var selectedText);
        MoleculeActionHelper.CopySmiles(
            MoleculeActionHelper.ResolveSmilesWithTextFallback(ExtractSmiles(title, altText), selectedText),
            "Could not find SMILES structure from the selected image or text.");
    }

    public static void CopySelectedMoleculeInchi(MSWord.Application app)
    {
        GetSelectionTexts(app, out var altText, out var title, out var selectedText);
        var targetData = MoleculeActionHelper.ResolveStructureOrText(ExtractSmiles(title, altText), ExtractStructure(altText, title), selectedText);
        MoleculeActionHelper.CopyInchi(
            targetData,
            "Could not generate InChI from the selected structure or text.");
    }

    public static void CopySelectedMoleculeCdxml(MSWord.Application app)
    {
        GetSelectionTexts(app, out var altText, out var title, out var selectedText);
        var targetData = MoleculeActionHelper.ResolveStructureOrText(ExtractStructure(altText, title), ExtractSmiles(title, altText), selectedText);
        MoleculeActionHelper.CopyCdxml(
            targetData,
            "Could not generate ChemDraw XML (CDXML) from the selected structure or text.");
    }

    public static void CopySelectedMoleculeKet(MSWord.Application app)
    {
        GetSelectionTexts(app, out var altText, out var title, out var selectedText);
        MoleculeActionHelper.CopyKet(
            MoleculeActionHelper.ResolveKetWithTextFallback(ExtractStructure(altText, title), selectedText),
            "Could not find canvas structure (KET) from the selected image or text.");
    }

    public static void PasteStructureFromSelectionOrClipboard(MSWord.Application app)
    {
        try
        {
            if (app.Documents.Count == 0)
            {
                app.Documents.Add();
            }

            var sel = app.Selection;
            var hwnd = GetHwnd(app);
            var candidates = new System.Collections.Generic.List<PasteStructureCandidate<bool>>(6);

            if (sel != null && sel.Start != sel.End)
                candidates.Add(new PasteStructureCandidate<bool>(CleanWordText(sel.Text), tag: true));

            candidates.Add(new PasteStructureCandidate<bool>(() =>
            {
                GetSelectionTexts(app, out _, out _, out var shapeText);
                return CleanWordText(shapeText);
            }, tag: false));

            SafeClipboard.AppendPasteStructureClipboardCandidates(candidates, clipboardTag: false, plainTextCleaner: CleanWordText);

            var outcome = PasteStructureWorkflow.ResolveCandidates(
                candidates, RenderOptions.Default, hwnd, out var res, out bool clearSelection);

            if (outcome == PasteStructureOutcome.Resolved && res != null)
            {
                if (clearSelection && sel != null)
                    sel.Text = "";
                InsertMoleculeAsPicture(app, res.Ket, res.Smiles ?? "", res.PngBytes);
                return;
            }

            if (outcome == PasteStructureOutcome.NotFound)
            {
                DialogHelper.ShowInfo(
                    "No valid SMILES, InChI, ChemDraw (CDX/CDXML), KET, or chemical name/CAS found in selection or clipboard.\nPlease copy a ChemDraw structure (Ctrl+C) or highlight/copy a SMILES string (e.g. CC(=O)Oc1ccccc1C(=O)O), CAS number (e.g. 50-78-2), or compound name (e.g. Aspirin) first.",
                    hwnd);
            }
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while inserting structure from clipboard:\n" + ex.Message, GetHwnd(app));
        }
    }

    public static void CopySelectedMoleculeInfo(MSWord.Application app) => ShowSelectedMoleculeInfo(app);

    public static MoleculeInfo? GetSelectedMoleculeInfo(MSWord.Application app, bool resolvePubChem = false)
    {
        GetSelectionTexts(app, out var altText, out var title, out var selectedText);
        if (altText != null || title != null)
        {
            var molstarInfo = MoleculeActionHelper.TryResolveMolstarInfo(altText, title, resolvePubChem);
            if (molstarInfo != null) return molstarInfo;
        }

        var targetData = MoleculeActionHelper.ResolveStructureOrText(ExtractSmiles(title, altText), ExtractStructure(altText, title), selectedText);
        return string.IsNullOrEmpty(targetData) ? null : CompoundInfoResolver.TryGetMoleculeInfo(targetData, resolvePubChem);
    }

    public static void CopySelectedSubstanceName(MSWord.Application app) =>
        MoleculeActionHelper.CopySubstanceName(r => GetSelectedMoleculeInfo(app, r), "Could not resolve substance name from the selected structure.");

    public static void CopySelectedFormula(MSWord.Application app) =>
        MoleculeActionHelper.CopyFormula(r => GetSelectedMoleculeInfo(app, r), "Could not compute formula from the selected structure.");

    public static void CopySelectedMolecularWeight(MSWord.Application app) =>
        MoleculeActionHelper.CopyMolecularWeight(r => GetSelectedMoleculeInfo(app, r), "Could not compute molecular weight from the selected structure.");

    public static void CopySelectedInchiKey(MSWord.Application app) =>
        MoleculeActionHelper.CopyInchiKey(r => GetSelectedMoleculeInfo(app, r), "Could not generate InChIKey from the selected structure.");

    public static void CopySelectedAllSummary(MSWord.Application app) =>
        MoleculeActionHelper.CopySummary(r => GetSelectedMoleculeInfo(app, r), MoleculeSummaryFormat.ExcelTsvWithHeader, "Molecule Info", "Copied summary", "Could not retrieve molecule info from the selected structure.", "molecule summary");

    public static void CopySelectedTsvRow(MSWord.Application app) =>
        MoleculeActionHelper.CopySummary(r => GetSelectedMoleculeInfo(app, r), MoleculeSummaryFormat.ExcelTsvRow, "Excel Row (TSV)", "Copied row", "Could not retrieve molecule info from the selected structure.", "TSV row");

    public static void CopySelectedMultiLine(MSWord.Application app) =>
        MoleculeActionHelper.CopySummary(r => GetSelectedMoleculeInfo(app, r), MoleculeSummaryFormat.MultiLine, "Multi-Line List", "Copied list", "Could not retrieve molecule info from the selected structure.", "multi-line list");

    public static void CopySelectedMarkdown(MSWord.Application app) =>
        MoleculeActionHelper.CopySummary(r => GetSelectedMoleculeInfo(app, r), MoleculeSummaryFormat.MarkdownTable, "Markdown Table", "Copied table", "Could not retrieve molecule info from the selected structure.", "markdown table");

    public static void ShowSelectedMoleculeInfo(MSWord.Application app) =>
        MoleculeActionHelper.ShowMoleculeInfoDialog(
            r => GetSelectedMoleculeInfo(app, r),
            GetHwnd(app),
            "Could not retrieve molecule properties from the selected structure.\nPlease select a molecular structure picture or text first.");

    public static void CopySelectedMoleculeSvg(MSWord.Application app)
    {
        GetSelectionTexts(app, out var altText, out var title, out var selectedText);
        var targetData = MoleculeActionHelper.ResolveStructureOrText(ExtractStructure(altText, title), ExtractSmiles(title, altText), selectedText);
        var style = StructureMetadata.ExtractStyle(title, altText);
        var hl = StructureMetadata.ExtractHighlight(title, altText);
        RenderOptions? opts = null;
        if ((!string.IsNullOrWhiteSpace(style) || !string.IsNullOrWhiteSpace(hl)) &&
            RenderOptions.TryParse(style, hl, out var parsed, out _))
        {
            opts = parsed;
        }
        MoleculeActionHelper.CopySvg(
            targetData,
            "Could not render SVG from the selected structure or text.",
            title: "Vector SVG",
            successMessage: "Scalable SVG copied to clipboard",
            options: opts);
    }

    private static void Collect2DGraphics<T>(
        System.Collections.IEnumerable items,
        Func<T, (string? Alt, string? Title)> readMeta,
        System.Collections.Generic.List<(T Item, string RawStructure, string? ExistingStyle, string? ExistingHl)> output,
        bool stopAtFirst = false)
    {
        foreach (object obj in items)
        {
            if (obj is not T item) continue;
            try
            {
                var (alt, title) = readMeta(item);
                if (StructureMetadata.IsMolstar(alt, title))
                    continue;
                var raw = ExtractStructure(alt, title);
                if (!string.IsNullOrEmpty(raw))
                {
                    output.Add((item, raw!, StructureMetadata.ExtractStyle(title, alt), StructureMetadata.ExtractHighlight(title, alt)));
                    if (stopAtFirst) break;
                }
            }
            catch { }
        }
    }

    public static void OpenStyleEditor(MSWord.Application app)
    {
        try
        {
            if (app.Documents.Count == 0 || app.ActiveDocument == null)
            {
                DialogHelper.ShowInfo("No active Word document found.", GetHwnd(app));
                return;
            }

            var doc = app.ActiveDocument;
            var sel = app.Selection;
            int selCount = 0;
            string? previewStructure = null;
            string? initialStyle = null;
            string? initialHl = null;

            if (sel != null)
            {
                var selInline = new System.Collections.Generic.List<(MSWord.InlineShape, string, string?, string?)>();
                var selFloat = new System.Collections.Generic.List<(MSWord.Shape, string, string?, string?)>();
                Collect2DGraphics<MSWord.InlineShape>(sel.InlineShapes, s => (s.AlternativeText, s.Title), selInline);
                Collect2DGraphics<MSWord.Shape>(sel.ShapeRange, s => (s.AlternativeText, s.Title), selFloat);
                selCount = selInline.Count + selFloat.Count;
                if (selInline.Count > 0)
                    (_, previewStructure, initialStyle, initialHl) = selInline[0];
                else if (selFloat.Count > 0)
                    (_, previewStructure, initialStyle, initialHl) = selFloat[0];
            }

            if (previewStructure == null)
            {
                var firstInline = new System.Collections.Generic.List<(MSWord.InlineShape, string, string?, string?)>();
                Collect2DGraphics<MSWord.InlineShape>(doc.InlineShapes, s => (s.AlternativeText, s.Title), firstInline, stopAtFirst: true);
                if (firstInline.Count > 0)
                {
                    (_, previewStructure, initialStyle, initialHl) = firstInline[0];
                }
            }

            if (previewStructure == null)
            {
                var firstFloat = new System.Collections.Generic.List<(MSWord.Shape, string, string?, string?)>();
                Collect2DGraphics<MSWord.Shape>(doc.Shapes, s => (s.AlternativeText, s.Title), firstFloat, stopAtFirst: true);
                if (firstFloat.Count > 0)
                {
                    (_, previewStructure, initialStyle, initialHl) = firstFloat[0];
                }
            }

            var req = new StyleEditorRequest
            {
                HostApp = "Word",
                PreviewStructure = previewStructure,
                InitialStyle = initialStyle,
                InitialHighlight = initialHl,
                HasSelection = selCount > 0,
                IsMultiSelection = selCount > 1,
                SelectionScopeLabel = selCount > 0 ? $"Selected structures ({selCount})" : "Selected structures",
                AllScopeLabel = "Entire Word document",
                DefaultApplyToAll = selCount == 0
            };

            var res = StyleEditorDialog.ShowModal(req, GetHwnd(app));
            if (res == null) return;

            ApplyStyleCore(
                app,
                res.Style,
                res.Highlight,
                presetLabel: string.IsNullOrWhiteSpace(res.Style) ? "Standard Color" : res.Style,
                mergeMode: res.PreservePerItemGeometry ? StyleMergeMode.PreservePerItemGeometry : StyleMergeMode.OverwriteAll,
                forceAll: res.ApplyToAll);
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("Error opening Style Editor:\n" + ex.Message, GetHwnd(app));
        }
    }

    public static int ApplyStylePreset(MSWord.Application app, StylePreset preset)
        => ApplyStylePreset(app, preset.Style, preset.Label);

    public static int ApplyStylePreset(MSWord.Application app, string style, string presetLabel = "Preset")
        => ApplyStyleCore(app, style, highlightOverride: null, presetLabel: presetLabel, mergeMode: StyleMergeMode.QuickPreset, forceAll: false);

    private static int ApplyStyleCore(
        MSWord.Application app,
        string style,
        string? highlightOverride,
        string presetLabel,
        StyleMergeMode mergeMode,
        bool forceAll)
    {
        int updated = 0;
        try
        {
            if (app.Documents.Count == 0 || app.ActiveDocument == null)
                return 0;

            var doc = app.ActiveDocument;
            var sel = app.Selection;
            bool useSelection = !forceAll && sel != null && (sel.InlineShapes.Count > 0 || sel.ShapeRange.Count > 0);

            // Single-pass metadata collection (avoids repeated COM property reads).
            var inlineList = new System.Collections.Generic.List<(MSWord.InlineShape Shape, string RawStructure, string? ExistingStyle, string? ExistingHl)>();
            Collect2DGraphics<MSWord.InlineShape>(
                useSelection ? sel!.InlineShapes : doc.InlineShapes,
                s => (s.AlternativeText, s.Title),
                inlineList);

            var floatList = new System.Collections.Generic.List<(MSWord.Shape Shape, string RawStructure, string? ExistingStyle, string? ExistingHl)>();
            Collect2DGraphics<MSWord.Shape>(
                useSelection ? (System.Collections.IEnumerable)sel!.ShapeRange : doc.Shapes,
                s => (s.AlternativeText, s.Title),
                floatList);

            if (inlineList.Count > 0 || floatList.Count > 0)
            {
                var batch = new StyleBatchRenderer(style, highlightOverride, mergeMode);
                var prevScreen = app.ScreenUpdating;
                bool undoStarted = false;
                try
                {
                    app.ScreenUpdating = false;
                    try
                    {
                        app.UndoRecord.StartCustomRecord($"func_SMILES2IMG Style Presets ({presetLabel})");
                        undoStarted = true;
                    }
                    catch { }

                    void ApplyToList<T>(
                        System.Collections.Generic.List<(T Shape, string RawStructure, string? ExistingStyle, string? ExistingHl)> list,
                        Action<T, StyleBatchRenderResult> replace)
                    {
                        foreach (var (s, raw, existingStyle, existingHl) in list)
                        {
                            try
                            {
                                if (!batch.TryRender(raw, existingStyle, existingHl, out var rendered))
                                    continue;
                                replace(s, rendered);
                                updated++;
                            }
                            catch { }
                        }
                    }

                    ApplyToList(inlineList, (s, r) =>
                        ReplaceInlineShape(s, r.Ket, r.Smiles ?? "", r.PngBytes, selectNew: false, style: r.MinimalStyle, highlight: r.EffectiveHighlight));
                    ApplyToList(floatList, (s, r) =>
                        ReplaceShape(s, r.Ket, r.Smiles ?? "", r.PngBytes, selectNew: false, style: r.MinimalStyle, highlight: r.EffectiveHighlight));
                }
                finally
                {
                    if (undoStarted)
                    {
                        try { app.UndoRecord.EndCustomRecord(); } catch { }
                    }
                    try { app.ScreenUpdating = prevScreen; } catch { }
                }
            }

            if (updated > 0)
                MoleculeNotification.NotifyInfo(StylePresets.NotificationTitle, $"Updated {updated} structure(s) to {presetLabel}");
            else
                MoleculeNotification.NotifyWarning(StylePresets.NotificationTitle, "No SMILES structures found in the active document.");
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning(StylePresets.NotificationTitle, "Error applying style preset: " + ex.Message);
        }
        return updated;
    }

    private static IntPtr GetHwnd(MSWord.Application app)
    {
        try
        {
            if (app.ActiveWindow != null)
                return new IntPtr(app.ActiveWindow.Hwnd);
        }
        catch { }
        return IntPtr.Zero;
    }
}
