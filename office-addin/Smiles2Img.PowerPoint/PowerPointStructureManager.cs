using System;
using System.Collections.Generic;
using System.Threading;
using Smiles2Img.Editors;
using Smiles2Img.Office;
using Smiles2Img.Rendering;
using Smiles2Img.UI;
using MsoShapeType = Microsoft.Office.Core.MsoShapeType;
using MsoTriState = Microsoft.Office.Core.MsoTriState;
using MSPowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace Smiles2Img.PowerPoint;

public static partial class PowerPointStructureManager
{
    private static int _isDoubleClickHandling;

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
            if (KetcherResultHelper.TryShowInsertDialog("PowerPoint", selText, GetHwnd(app), out var outcome))
                InsertMoleculeAsPicture(app, slide, outcome.Ket, outcome.Smiles, outcome.PngBytes, outcome.EffectiveStyle);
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

            var meta = ReadShapeMetadata(targetShape);
            if (meta.IsMolstar)
            {
                EditSelectedMolstar(app, targetShape);
                return;
            }

            var currentStructure = meta.ResolveStructure();
            if (string.IsNullOrEmpty(currentStructure))
            {
                DialogHelper.ShowInfo(
                    "The selected object is not a SMILES/KET molecule structure image.",
                    GetHwnd(app));
                return;
            }

            var existingStyle = meta.ResolveStyle();
            var existingHighlight = meta.ResolveHighlight();

            if (KetcherResultHelper.TryShowEditDialog("PowerPoint", currentStructure!, existingStyle, existingHighlight, GetHwnd(app), out var outcome))
                ReplaceShape(targetShape, outcome.Ket, outcome.Smiles, outcome.PngBytes, selectNew: true, style: outcome.EffectiveStyle, highlight: existingHighlight);
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while editing molecule:\n" + ex.Message, GetHwnd(app));
        }
    }

    internal static Action? TryPrepareFloatingDoubleClickAction(MSPowerPoint.Application app)
    {
        if (Volatile.Read(ref _isDoubleClickHandling) != 0 || app == null) return null;
        try
        {
            var sel = app.ActiveWindow?.Selection;
            if (sel != null && sel.Type == MSPowerPoint.PpSelectionType.ppSelectionShapes && sel.ShapeRange.Count > 0)
            {
                var targetShape = sel.ShapeRange[1];
                var meta = ReadShapeMetadata(targetShape);
                if (!string.IsNullOrEmpty(meta.ResolveStructure()))
                {
                    return () =>
                    {
                        if (Interlocked.Exchange(ref _isDoubleClickHandling, 1) != 0)
                            return;
                        try
                        {
                            if (meta.IsMolstar)
                                EditSelectedMolstar(app, targetShape);
                            else
                                EditSelectedMolecule(app, targetShape);
                        }
                        finally
                        {
                            Volatile.Write(ref _isDoubleClickHandling, 0);
                        }
                    };
                }
            }
        }
        catch { }
        return null;
    }

    public static void OnWindowBeforeDoubleClick(MSPowerPoint.Selection sel, ref bool cancel)
    {
        if (Interlocked.Exchange(ref _isDoubleClickHandling, 1) != 0) return;
        try
        {
            if (sel != null && sel.Type == MSPowerPoint.PpSelectionType.ppSelectionShapes && sel.ShapeRange.Count > 0)
            {
                var shape = sel.ShapeRange[1];
                var meta = ReadShapeMetadata(shape);
                if (!string.IsNullOrEmpty(meta.ResolveStructure()))
                {
                    cancel = true;
                    if (meta.IsMolstar)
                        EditSelectedMolstar(sel.Application, shape);
                    else
                        EditSelectedMolecule(sel.Application, shape);
                }
            }
        }
        catch { }
        finally
        {
            Volatile.Write(ref _isDoubleClickHandling, 0);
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
        MSPowerPoint.Slide slide,
        string? ket,
        string smiles,
        byte[] pngBytes,
        float left,
        float top,
        float width,
        float height,
        string? style = null)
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

            ApplyShapeMetadata(shape, ket, smiles, style);
            shape.Select();
        });
    }

    private static void InsertMoleculeAsPicture(
        MSPowerPoint.Application app,
        MSPowerPoint.Slide slide,
        string? ket,
        string smiles,
        byte[] pngBytes,
        string? style = null)
    {
        var (slideWidth, slideHeight) = GetSlideDimensions(app);
        var (width, height) = ImageBoundsHelper.GetScaledDimensions(pngBytes, 240f, 180f, scale: 0.75f);
        float left = Math.Max(50f, (slideWidth - width) / 2f);
        float top = Math.Max(50f, (slideHeight - height) / 2f);
        InsertMoleculeAsPictureAt(slide, ket, smiles, pngBytes, left, top, width, height, style);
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
            string? altText, string? title, string? molstarTag,
            string? ketTag, string? smilesTag, string? styleTag, string? highlightTag)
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
            !string.IsNullOrWhiteSpace(MolstarTag) ||
            StructureMetadata.IsMolstar(AltText, Title);

        public string? ResolveStructure()
        {
            if (!string.IsNullOrWhiteSpace(KetTag)) return KetTag!.Trim();
            var fromAlt = StructureMetadata.ExtractStructure(AltText, Title);
            if (!string.IsNullOrEmpty(fromAlt)) return fromAlt;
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

            var candidates = new List<PasteStructureCandidate<bool>>(5)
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
                    // Add-Then-Delete: never lose the user's original TextBox if picture insertion fails.
                    InsertMoleculeAsPictureAt(slide, res.Ket, res.Smiles ?? "", res.PngBytes, left, top, width, height);
                    try { selectedShape.Delete(); } catch { }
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
        try
        {
            return new IntPtr(app.HWND);
        }
        catch { }
        return IntPtr.Zero;
    }
}
