using System;
using System.Windows.Forms;
using Smiles2Img.Rendering;
using Smiles2Img.Network;
using Smiles2Img.Editors;
using Smiles2Img.UI;
using Smiles2Img.Office;
using MsoShapeType = Microsoft.Office.Core.MsoShapeType;
using MsoTriState = Microsoft.Office.Core.MsoTriState;
using MSPowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace Smiles2Img.PowerPoint;

public static partial class PowerPointStructureManager
{
    public static void InsertMolecule(MSPowerPoint.Application app)
    {
        try
        {
            var sel = app.ActiveWindow?.Selection;
            if (sel != null && sel.Type == MSPowerPoint.PpSelectionType.ppSelectionShapes && sel.ShapeRange.Count > 0)
            {
                var targetShape = sel.ShapeRange[1];
                if (!string.IsNullOrEmpty(ExtractStructure(targetShape)))
                {
                    EditSelectedMolecule(app, targetShape);
                    return;
                }
            }

            var slide = EnsureActiveSlide(app);
            if (slide == null)
            {
                DialogHelper.ShowInfo(
                    "No active slide found.\nPlease select a slide to insert the molecule structure first.",
                    GetHwnd(app));
                return;
            }

            GetSelectedShapeOrText(app, out _, out var selText);
            var initialStructure = KetcherResultHelper.ExtractPreloadForKetcher(selText);
            using var form = KetcherForm.Rent("PowerPoint", initialStructure);
            var result = DialogHelper.ShowModalDialog(form, GetHwnd(app));

            if (result == DialogResult.OK && (!string.IsNullOrWhiteSpace(form.ResultKet) || !string.IsNullOrWhiteSpace(form.ResultSmiles)))
            {
                var ket = form.ResultKet;
                var smiles = form.ResultSmiles?.Trim() ?? "";
                var pngBytes = KetcherResultHelper.ResolvePngBytes(form, ket, smiles);
                if (pngBytes == null) return;
                InsertMoleculeAsPicture(app, slide, ket, smiles, pngBytes);
            }
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while inserting molecule:\n" + ex.Message, GetHwnd(app));
        }
    }

    public static void EditSelectedMolecule(MSPowerPoint.Application app, MSPowerPoint.Shape? targetShape = null)
    {
        try
        {
            if (targetShape == null)
            {
                var sel = app.ActiveWindow?.Selection;
                if (sel == null || sel.Type != MSPowerPoint.PpSelectionType.ppSelectionShapes || sel.ShapeRange.Count == 0)
                {
                    DialogHelper.ShowInfo(
                        "No molecular structure image selected.\nPlease select a molecular structure picture first.",
                        GetHwnd(app));
                    return;
                }

                targetShape = sel.ShapeRange[1];
            }

            if (StructureMetadata.IsMolstar(targetShape.AlternativeText, targetShape.Title))
            {
                EditSelectedMolstar(app, targetShape);
                return;
            }

            var currentStructure = ExtractStructure(targetShape);
            if (string.IsNullOrEmpty(currentStructure))
            {
                DialogHelper.ShowInfo(
                    "The selected object is not a SMILES/KET molecule structure image.",
                    GetHwnd(app));
                return;
            }

            var meta = ReadShapeMetadata(targetShape);
            var existingStyle = meta.ResolveStyle();
            var existingHighlight = meta.ResolveHighlight();

            using var form = KetcherForm.Rent("PowerPoint", currentStructure ?? "", existingStyle);
            var result = DialogHelper.ShowModalDialog(form, GetHwnd(app));

            if (result == DialogResult.OK && (!string.IsNullOrWhiteSpace(form.ResultKet) || !string.IsNullOrWhiteSpace(form.ResultSmiles)))
            {
                var newKet = form.ResultKet;
                var newSmiles = form.ResultSmiles?.Trim() ?? "";
                var newPngBytes = KetcherResultHelper.ResolvePngBytesWithPreservedStyle(
                    form, newKet, newSmiles, existingStyle, existingHighlight, out var effectiveStyle);
                if (newPngBytes == null) return;
                ReplaceShape(targetShape, newKet, newSmiles, newPngBytes, selectNew: true, style: effectiveStyle, highlight: existingHighlight);
            }
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while editing molecule:\n" + ex.Message, GetHwnd(app));
        }
    }

    private static bool _isDoubleClickHandling;

    public static void OnWindowBeforeDoubleClick(MSPowerPoint.Selection sel, ref bool cancel)
    {
        if (_isDoubleClickHandling) return;
        _isDoubleClickHandling = true;
        try
        {
            if (sel != null && sel.Type == MSPowerPoint.PpSelectionType.ppSelectionShapes && sel.ShapeRange.Count > 0)
            {
                var shape = sel.ShapeRange[1];
                if (!string.IsNullOrEmpty(ExtractStructure(shape)))
                {
                    cancel = true;
                    if (StructureMetadata.IsMolstar(shape.AlternativeText, shape.Title))
                    {
                        EditSelectedMolstar(sel.Application, shape);
                    }
                    else
                    {
                        EditSelectedMolecule(sel.Application, shape);
                    }
                }
            }
        }
        catch { }
        finally
        {
            _isDoubleClickHandling = false;
        }
    }

    private static (float Width, float Height) GetSlideDimensions(MSPowerPoint.Application app)
    {
        try
        {
            return (app.ActivePresentation.PageSetup.SlideWidth, app.ActivePresentation.PageSetup.SlideHeight);
        }
        catch
        {
            return (960f, 540f);
        }
    }

    private static void InsertMoleculeAsPictureAt(
        MSPowerPoint.Slide slide, string? ket, string smiles, byte[] pngBytes, float left, float top, float width, float height)
    {
        TempFileScope.WithTempFile(pngBytes, "structure", "png", tempFile =>
        {
            var shape = slide.Shapes.AddPicture(
                FileName: tempFile,
                LinkToFile: MsoTriState.msoFalse,
                SaveWithDocument: MsoTriState.msoTrue,
                Left: left,
                Top: top,
                Width: width,
                Height: height);

            ApplyShapeMetadata(shape, ket, smiles);
            shape.Select();
        });
    }

    private static void InsertMoleculeAsPicture(MSPowerPoint.Application app, MSPowerPoint.Slide slide, string? ket, string smiles, byte[] pngBytes)
    {
        var (slideWidth, slideHeight) = GetSlideDimensions(app);
        var (width, height) = ImageBoundsHelper.GetScaledDimensions(pngBytes, 240f, 180f, scale: 0.75f);
        float left = Math.Max(50f, (slideWidth - width) / 2f);
        float top = Math.Max(50f, (slideHeight - height) / 2f);
        InsertMoleculeAsPictureAt(slide, ket, smiles, pngBytes, left, top, width, height);
    }

    private static void ReplaceShape(
        MSPowerPoint.Shape oldShape,
        string? newKet,
        string newSmiles,
        byte[] pngBytes,
        bool selectNew = true,
        string? style = null,
        string? highlight = null)
    {
        TempFileScope.WithTempFile(pngBytes, "structure", "png", tempFile =>
        {
            var slide = (MSPowerPoint.Slide)oldShape.Parent;
            var (left, top, newWidth, newHeight) = ImageBoundsHelper.FitReplacementBounds(
                oldShape.Left, oldShape.Top, oldShape.Width, oldShape.Height, pngBytes);

            // Add-Then-Configure-Then-Delete: never lose the original shape if AddPicture fails.
            var newShape = slide.Shapes.AddPicture(
                FileName: tempFile,
                LinkToFile: MsoTriState.msoFalse,
                SaveWithDocument: MsoTriState.msoTrue,
                Left: left,
                Top: top,
                Width: newWidth,
                Height: newHeight);

            ApplyShapeMetadata(newShape, newKet, newSmiles, style, highlight);
            try { oldShape.Delete(); } catch { }
            if (selectNew)
            {
                try { newShape.Select(); } catch { }
            }
        });
    }

    private static void ApplyShapeMetadata(
        MSPowerPoint.Shape shape,
        string? ket,
        string? smiles,
        string? style = null,
        string? highlight = null)
    {
        shape.AlternativeText = StructureMetadata.FormatAlternativeText(ket, smiles);
        shape.Title = StructureMetadata.FormatTitleWithStyle(smiles, style, highlight);
        try { shape.LockAspectRatio = MsoTriState.msoTrue; } catch { }
        if (!string.IsNullOrEmpty(ket)) try { shape.Tags.Add("KET", ket); } catch { }
        if (!string.IsNullOrEmpty(smiles)) try { shape.Tags.Add("SMILES", smiles); } catch { }
        if (!string.IsNullOrWhiteSpace(style)) try { shape.Tags.Add("STYLE", style!.Trim()); } catch { }
        if (!string.IsNullOrWhiteSpace(highlight)) try { shape.Tags.Add("HL", highlight!.Trim()); } catch { }
    }

    private readonly struct ShapeMetadataSnapshot
    {
        public string? AltText { get; }
        public string? Title { get; }
        public string? MolstarTag { get; }
        public string? KetTag { get; }
        public string? SmilesTag { get; }
        public string? StyleTag { get; }
        public string? HighlightTag { get; }

        public ShapeMetadataSnapshot(
            string? altText,
            string? title,
            string? molstarTag,
            string? ketTag,
            string? smilesTag,
            string? styleTag = null,
            string? highlightTag = null)
        {
            AltText = altText;
            Title = title;
            MolstarTag = molstarTag;
            KetTag = ketTag;
            SmilesTag = smilesTag;
            StyleTag = styleTag;
            HighlightTag = highlightTag;
        }

        public bool IsMolstar =>
            !string.IsNullOrWhiteSpace(MolstarTag) || StructureMetadata.IsMolstar(AltText, Title);

        public string? ResolveStructure()
        {
            if (IsMolstar) return AltText;
            if (!string.IsNullOrWhiteSpace(KetTag)) return KetTag!.Trim();
            var extracted = StructureMetadata.ExtractStructure(AltText, Title);
            if (!string.IsNullOrWhiteSpace(extracted)) return extracted;
            if (!string.IsNullOrWhiteSpace(SmilesTag)) return SmilesTag!.Trim();
            return null;
        }

        public string? ResolveSmiles()
        {
            if (!string.IsNullOrWhiteSpace(SmilesTag)) return SmilesTag!.Trim();
            return StructureMetadata.ExtractSmiles(Title, AltText);
        }

        public string? ResolveStyle()
        {
            if (!string.IsNullOrWhiteSpace(StyleTag)) return StyleTag!.Trim();
            return StructureMetadata.ExtractStyle(Title, AltText);
        }

        public string? ResolveHighlight()
        {
            if (!string.IsNullOrWhiteSpace(HighlightTag)) return HighlightTag!.Trim();
            return StructureMetadata.ExtractHighlight(Title, AltText);
        }
    }

    private static ShapeMetadataSnapshot ReadShapeMetadata(MSPowerPoint.Shape shape)
    {
        string? alt = null, title = null, molTag = null, ketTag = null, smilesTag = null, styleTag = null, hlTag = null;
        try { alt = shape.AlternativeText; } catch { }
        try { title = shape.Title; } catch { }
        try
        {
            var tags = shape.Tags;
            if (tags != null && tags.Count > 0)
            {
                try { molTag = tags["MOLSTAR"]; } catch { }
                try { ketTag = tags["KET"]; } catch { }
                try { smilesTag = tags["SMILES"]; } catch { }
                try { styleTag = tags["STYLE"]; } catch { }
                try { hlTag = tags["HL"]; } catch { }
            }
        }
        catch { }
        return new ShapeMetadataSnapshot(alt, title, molTag, ketTag, smilesTag, styleTag, hlTag);
    }

    public static string? ExtractStructure(MSPowerPoint.Shape shape) => ReadShapeMetadata(shape).ResolveStructure();

    public static string? ExtractSmiles(MSPowerPoint.Shape shape) => ReadShapeMetadata(shape).ResolveSmiles();

    private static void GetSelectedShapeOrText(MSPowerPoint.Application app, out MSPowerPoint.Shape? shape, out string? selectedText)
    {
        shape = null;
        selectedText = null;
        try
        {
            var sel = app.ActiveWindow?.Selection;
            if (sel == null) return;

            if (sel.Type == MSPowerPoint.PpSelectionType.ppSelectionShapes && sel.ShapeRange.Count > 0)
            {
                shape = sel.ShapeRange[1];
                if (string.IsNullOrEmpty(ExtractStructure(shape)) && string.IsNullOrEmpty(ExtractSmiles(shape)))
                {
                    try
                    {
                        if (shape.HasTextFrame == MsoTriState.msoTrue && shape.TextFrame.HasText == MsoTriState.msoTrue)
                        {
                            var text = shape.TextFrame.TextRange.Text?.Trim();
                            if (!string.IsNullOrWhiteSpace(text))
                                selectedText = text;
                        }
                    }
                    catch { }
                }
            }
            else if (sel.Type == MSPowerPoint.PpSelectionType.ppSelectionText && sel.TextRange != null)
            {
                selectedText = sel.TextRange.Text?.Trim();
            }
        }
        catch { }
    }

    private static string? ResolveTargetData(MSPowerPoint.Shape? shape, string? selectedText, bool structureFirst = false)
    {
        var extractedPrimary = shape == null
            ? null
            : (structureFirst ? ExtractStructure(shape) : ExtractSmiles(shape));
        var extractedSecondary = shape == null
            ? null
            : (structureFirst ? ExtractSmiles(shape) : ExtractStructure(shape));
        return MoleculeActionHelper.ResolveStructureOrText(extractedPrimary, extractedSecondary, selectedText);
    }

    public static void CopySelectedMoleculeSmiles(MSPowerPoint.Application app)
    {
        GetSelectedShapeOrText(app, out var shape, out var selectedText);
        if (shape == null && string.IsNullOrWhiteSpace(selectedText))
        {
            MoleculeNotification.NotifyWarning("SMILES", "Please select a molecular structure picture or text first.");
            return;
        }
        MoleculeActionHelper.CopySmiles(
            MoleculeActionHelper.ResolveSmilesWithTextFallback(shape != null ? ExtractSmiles(shape) : null, selectedText),
            "Could not find SMILES structure from the selected image or text.");
    }

    public static void CopySelectedMoleculeInchi(MSPowerPoint.Application app)
    {
        GetSelectedShapeOrText(app, out var shape, out var selectedText);
        MoleculeActionHelper.CopyInchi(
            ResolveTargetData(shape, selectedText),
            "Could not generate InChI from the selected structure or text.");
    }

    public static void CopySelectedMoleculeCdxml(MSPowerPoint.Application app)
    {
        GetSelectedShapeOrText(app, out var shape, out var selectedText);
        var targetData = ResolveTargetData(shape, selectedText, structureFirst: true);
        if (string.IsNullOrEmpty(targetData))
        {
            MoleculeNotification.NotifyWarning("ChemDraw XML (CDXML)", "Please select a molecular structure picture or text first.");
            return;
        }
        MoleculeActionHelper.CopyCdxml(
            targetData,
            "Could not generate ChemDraw XML (CDXML) from the selected structure or text.");
    }

    public static void CopySelectedMoleculeKet(MSPowerPoint.Application app)
    {
        GetSelectedShapeOrText(app, out var shape, out var selectedText);
        if (shape == null && string.IsNullOrWhiteSpace(selectedText))
        {
            MoleculeNotification.NotifyWarning("Canvas Data (KET)", "Please select a molecular structure picture or text first.");
            return;
        }
        MoleculeActionHelper.CopyKet(
            MoleculeActionHelper.ResolveKetWithTextFallback(shape != null ? ExtractStructure(shape) : null, selectedText),
            "Could not find canvas structure (KET) from the selected image or text.");
    }

    public static void CopySelectedMoleculeSvg(MSPowerPoint.Application app)
    {
        GetSelectedShapeOrText(app, out var shape, out var selectedText);
        var targetData = ResolveTargetData(shape, selectedText, structureFirst: true);
        if (string.IsNullOrEmpty(targetData))
        {
            MoleculeNotification.NotifyWarning("SVG Vector", "Please select a molecular structure picture or text first.");
            return;
        }
        RenderOptions? opts = null;
        if (shape != null)
        {
            var meta = ReadShapeMetadata(shape);
            var style = meta.ResolveStyle();
            var hl = meta.ResolveHighlight();
            if ((!string.IsNullOrWhiteSpace(style) || !string.IsNullOrWhiteSpace(hl)) &&
                RenderOptions.TryParse(style, hl, out var parsed, out _))
            {
                opts = parsed;
            }
        }
        MoleculeActionHelper.CopySvg(
            targetData,
            "Could not generate SVG vector image from the selected structure.",
            options: opts);
    }

    private static void Collect2DShapes(
        System.Collections.IEnumerable shapes,
        System.Collections.Generic.List<(MSPowerPoint.Shape Shape, string RawStructure, string Smiles, string? ExistingStyle, string? ExistingHl)> output,
        bool stopAtFirst = false)
    {
        foreach (MSPowerPoint.Shape s in shapes)
        {
            var meta = ReadShapeMetadata(s);
            if (meta.IsMolstar) continue;
            var raw = meta.ResolveStructure();
            if (!string.IsNullOrEmpty(raw))
            {
                output.Add((s, raw!, meta.ResolveSmiles() ?? "", meta.ResolveStyle(), meta.ResolveHighlight()));
                if (stopAtFirst) break;
            }
        }
    }

    public static void OpenStyleEditor(MSPowerPoint.Application app)
    {
        try
        {
            if (app.Presentations.Count == 0)
            {
                DialogHelper.ShowInfo("No active PowerPoint presentation found.", GetHwnd(app));
                return;
            }

            var selectedShapes = new System.Collections.Generic.List<(MSPowerPoint.Shape Shape, string RawStructure, string Smiles, string? ExistingStyle, string? ExistingHl)>();
            try
            {
                var sel = app.ActiveWindow?.Selection;
                if (sel != null && sel.Type == MSPowerPoint.PpSelectionType.ppSelectionShapes && sel.ShapeRange.Count > 0)
                    Collect2DShapes(sel.ShapeRange, selectedShapes);
            }
            catch { }

            int selCount = selectedShapes.Count;
            string? previewStructure = selCount > 0 ? selectedShapes[0].RawStructure : null;
            string? initialStyle = selCount > 0 ? selectedShapes[0].ExistingStyle : null;
            string? initialHl = selCount > 0 ? selectedShapes[0].ExistingHl : null;

            if (previewStructure == null)
            {
                var firstDeck = new System.Collections.Generic.List<(MSPowerPoint.Shape Shape, string RawStructure, string Smiles, string? ExistingStyle, string? ExistingHl)>();
                foreach (MSPowerPoint.Slide slide in app.ActivePresentation.Slides)
                {
                    Collect2DShapes(slide.Shapes, firstDeck, stopAtFirst: true);
                    if (firstDeck.Count > 0)
                    {
                        (_, previewStructure, _, initialStyle, initialHl) = firstDeck[0];
                        break;
                    }
                }
            }

            var req = new StyleEditorRequest
            {
                HostApp = "PowerPoint",
                PreviewStructure = previewStructure,
                InitialStyle = initialStyle,
                InitialHighlight = initialHl,
                HasSelection = selCount > 0,
                IsMultiSelection = selCount > 1,
                SelectionScopeLabel = selCount > 0 ? $"Selected shape(s) ({selCount})" : "Selected shape(s)",
                AllScopeLabel = "Entire presentation deck",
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

    public static void ApplyStylePreset(MSPowerPoint.Application app, StylePreset preset)
        => ApplyStylePreset(app, preset.Style, preset.Label);

    public static void ApplyStylePreset(MSPowerPoint.Application app, string style, string presetLabel)
        => ApplyStyleCore(app, style, highlightOverride: null, presetLabel: presetLabel, mergeMode: StyleMergeMode.QuickPreset, forceAll: false);

    private static void ApplyStyleCore(
        MSPowerPoint.Application app,
        string style,
        string? highlightOverride,
        string presetLabel,
        StyleMergeMode mergeMode,
        bool forceAll)
    {
        try
        {
            if (app.Presentations.Count == 0)
            {
                MoleculeNotification.NotifyWarning(StylePresets.NotificationTitle, "No active PowerPoint presentation found.");
                return;
            }

            var shapesToUpdate = new System.Collections.Generic.List<(MSPowerPoint.Shape Shape, string RawStructure, string Smiles, string? ExistingStyle, string? ExistingHl)>();
            bool hasShapeSelection = false;

            if (!forceAll)
            {
                try
                {
                    var sel = app.ActiveWindow?.Selection;
                    if (sel != null && sel.Type == MSPowerPoint.PpSelectionType.ppSelectionShapes && sel.ShapeRange.Count > 0)
                    {
                        hasShapeSelection = true;
                        Collect2DShapes(sel.ShapeRange, shapesToUpdate);
                    }
                }
                catch { }
            }

            // Parity with Excel/Word: only scan the entire presentation when NO shapes are selected (or forceAll).
            if (!hasShapeSelection)
            {
                foreach (MSPowerPoint.Slide slide in app.ActivePresentation.Slides)
                    Collect2DShapes(slide.Shapes, shapesToUpdate);
            }

            if (shapesToUpdate.Count > 0)
            {
                try { app.StartNewUndoEntry(); } catch { }
            }

            var batch = new StyleBatchRenderer(style, highlightOverride, mergeMode);
            int updated = 0;
            foreach (var (s, raw, smiles, existingStyle, existingHl) in shapesToUpdate)
            {
                if (!batch.TryRender(raw, existingStyle, existingHl, out var rendered))
                    continue;
                ReplaceShape(
                    s,
                    rendered.Ket ?? (raw.TrimStart().StartsWith("{", StringComparison.Ordinal) ? raw : null),
                    !string.IsNullOrEmpty(smiles) ? smiles : (rendered.Smiles ?? ""),
                    rendered.PngBytes,
                    selectNew: false,
                    style: rendered.MinimalStyle,
                    highlight: rendered.EffectiveHighlight);
                updated++;
            }

            if (updated > 0)
                MoleculeNotification.NotifyInfo(StylePresets.NotificationTitle, $"Updated {updated} structure(s) to {presetLabel}");
            else if (hasShapeSelection)
                MoleculeNotification.NotifyWarning(StylePresets.NotificationTitle, "No 2D SMILES/KET structures found in the selected shape(s).");
            else
                MoleculeNotification.NotifyWarning(StylePresets.NotificationTitle, "No SMILES/KET structures found in the active presentation.");
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning(StylePresets.NotificationTitle, "Error applying style preset: " + ex.Message);
        }
    }

    private static bool IsReplaceableTextShape(MSPowerPoint.Shape? shape)
    {
        if (shape == null) return false;
        try
        {
            if (!string.IsNullOrEmpty(ExtractStructure(shape)) || !string.IsNullOrEmpty(ExtractSmiles(shape)))
                return false;
            if (shape.HasTextFrame != MsoTriState.msoTrue)
                return false;
            return shape.Type is MsoShapeType.msoTextBox or MsoShapeType.msoAutoShape or MsoShapeType.msoPlaceholder;
        }
        catch
        {
            return false;
        }
    }

    public static void PasteStructureFromClipboard(MSPowerPoint.Application app)
    {
        try
        {
            var slide = EnsureActiveSlide(app);
            if (slide == null)
            {
                DialogHelper.ShowInfo(
                    "No active slide found.\nPlease select a slide to insert the molecule structure first.",
                    GetHwnd(app));
                return;
            }

            bool isShapeSelection = false;
            try
            {
                isShapeSelection = app.ActiveWindow?.Selection?.Type == MSPowerPoint.PpSelectionType.ppSelectionShapes;
            }
            catch { }

            var hwnd = GetHwnd(app);
            GetSelectedShapeOrText(app, out var selectedShape, out var selectedText);
            bool canReplaceTextShape = isShapeSelection && IsReplaceableTextShape(selectedShape);

            var candidates = new System.Collections.Generic.List<PasteStructureCandidate<bool>>(5)
            {
                new(selectedText, tag: canReplaceTextShape)
            };
            SafeClipboard.AppendPasteStructureClipboardCandidates(candidates, clipboardTag: false);

            var outcome = PasteStructureWorkflow.ResolveCandidates(
                candidates, RenderOptions.Default, hwnd, out var res, out bool replaceShape);

            if (outcome == PasteStructureOutcome.Resolved && res != null)
            {
                if (replaceShape && selectedShape != null)
                {
                    var (slideWidth, slideHeight) = GetSlideDimensions(app);
                    var (left, top, width, height) = ImageBoundsHelper.FitTextBoxReplacementBounds(
                        selectedShape.Left, selectedShape.Top, selectedShape.Width, selectedShape.Height,
                        slideWidth, slideHeight, res.PngBytes);
                    selectedShape.Delete();
                    InsertMoleculeAsPictureAt(slide, res.Ket, res.Smiles ?? "", res.PngBytes, left, top, width, height);
                    return;
                }

                InsertMoleculeAsPicture(app, slide, res.Ket, res.Smiles ?? "", res.PngBytes);
                return;
            }

            if (outcome == PasteStructureOutcome.NotFound)
            {
                DialogHelper.ShowInfo(
                    "No valid SMILES, InChI, ChemDraw (CDX/CDXML), KET, or chemical name/CAS found in clipboard or selected text.\nPlease select a TextBox or copy a ChemDraw structure (Ctrl+C), SMILES string (e.g. CC(=O)Oc1ccccc1C(=O)O), CAS number (e.g. 50-78-2), or compound name (e.g. Aspirin) first.",
                    hwnd);
            }
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while inserting structure from clipboard:\n" + ex.Message, GetHwnd(app));
        }
    }

    public static void CopySelectedMoleculeInfo(MSPowerPoint.Application app) => ShowSelectedMoleculeInfo(app);

    public static MoleculeInfo? GetSelectedMoleculeInfo(MSPowerPoint.Application app, bool resolvePubChem = false)
    {
        GetSelectedShapeOrText(app, out var shape, out var selectedText);
        if (shape != null)
        {
            var molstarInfo = MoleculeActionHelper.TryResolveMolstarInfo(shape.AlternativeText, shape.Title, resolvePubChem);
            if (molstarInfo != null) return molstarInfo;
        }

        var targetData = ResolveTargetData(shape, selectedText);
        return string.IsNullOrEmpty(targetData) ? null : CompoundInfoResolver.TryGetMoleculeInfo(targetData, resolvePubChem);
    }

    public static void CopySelectedSubstanceName(MSPowerPoint.Application app) =>
        MoleculeActionHelper.CopySubstanceName(r => GetSelectedMoleculeInfo(app, r), "Could not resolve substance name from the selected structure.");

    public static void CopySelectedFormula(MSPowerPoint.Application app) =>
        MoleculeActionHelper.CopyFormula(r => GetSelectedMoleculeInfo(app, r), "Could not compute formula from the selected structure.");

    public static void CopySelectedMolecularWeight(MSPowerPoint.Application app) =>
        MoleculeActionHelper.CopyMolecularWeight(r => GetSelectedMoleculeInfo(app, r), "Could not compute molecular weight from the selected structure.");

    public static void CopySelectedInchiKey(MSPowerPoint.Application app) =>
        MoleculeActionHelper.CopyInchiKey(r => GetSelectedMoleculeInfo(app, r), "Could not generate InChIKey from the selected structure.");

    public static void CopySelectedAllSummary(MSPowerPoint.Application app) =>
        MoleculeActionHelper.CopySummary(r => GetSelectedMoleculeInfo(app, r), MoleculeSummaryFormat.ExcelTsvWithHeader, "Molecule Info", "Copied summary", "Could not retrieve molecule info from the selected structure.", "molecule summary");

    public static void CopySelectedTsvRow(MSPowerPoint.Application app) =>
        MoleculeActionHelper.CopySummary(r => GetSelectedMoleculeInfo(app, r), MoleculeSummaryFormat.ExcelTsvRow, "Excel Row (TSV)", "Copied row", "Could not retrieve molecule info from the selected structure.", "TSV row");

    public static void CopySelectedMultiLine(MSPowerPoint.Application app) =>
        MoleculeActionHelper.CopySummary(r => GetSelectedMoleculeInfo(app, r), MoleculeSummaryFormat.MultiLine, "Multi-Line List", "Copied list", "Could not retrieve molecule info from the selected structure.", "multi-line list");

    public static void CopySelectedMarkdown(MSPowerPoint.Application app) =>
        MoleculeActionHelper.CopySummary(r => GetSelectedMoleculeInfo(app, r), MoleculeSummaryFormat.MarkdownTable, "Markdown Table", "Copied table", "Could not retrieve molecule info from the selected structure.", "markdown table");

    public static void ShowSelectedMoleculeInfo(MSPowerPoint.Application app) =>
        MoleculeActionHelper.ShowMoleculeInfoDialog(
            r => GetSelectedMoleculeInfo(app, r),
            GetHwnd(app),
            "Could not retrieve molecule properties from the selected structure.\nPlease select a molecular structure picture or text on the slide first.");

    private static MSPowerPoint.Slide? EnsureActiveSlide(MSPowerPoint.Application app)
    {
        if (app.Presentations.Count == 0)
        {
            var pres = app.Presentations.Add();
            pres.Slides.Add(1, MSPowerPoint.PpSlideLayout.ppLayoutBlank);
        }
        else if (app.ActivePresentation.Slides.Count == 0)
        {
            app.ActivePresentation.Slides.Add(1, MSPowerPoint.PpSlideLayout.ppLayoutBlank);
        }

        try
        {
            if (app.ActiveWindow?.View?.Slide is MSPowerPoint.Slide slide)
                return slide;
        }
        catch { }

        try
        {
            if (app.ActiveWindow?.Selection?.SlideRange?.Count > 0)
                return app.ActiveWindow.Selection.SlideRange[1];
        }
        catch { }

        return null;
    }

    private static IntPtr GetHwnd(MSPowerPoint.Application app)
    {
        try
        {
            if (app.ActiveWindow != null)
                return new IntPtr(app.ActiveWindow.HWND);
        }
        catch { }
        return IntPtr.Zero;
    }
}
