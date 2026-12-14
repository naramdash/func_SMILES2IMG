using System;
using Smiles2Img.Editors;
using Smiles2Img.Office;
using Smiles2Img.Rendering;
using Smiles2Img.UI;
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

    private static void LockShapeAspectRatio(object shape)
    {
        try { ((dynamic)shape).LockAspectRatio = -1; } catch { }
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

        try
        {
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
        }
        catch { }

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
                app.Documents.Add();

            GetSelectionTexts(app, out _, out _, out var selText);
            if (KetcherResultHelper.TryShowInsertDialog("Word", selText, GetHwnd(app), out var outcome))
                InsertMoleculeAsPicture(app, outcome.Ket, outcome.Smiles, outcome.PngBytes, outcome.EffectiveStyle);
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

            if (KetcherResultHelper.TryShowEditDialog("Word", currentStructure!, existingStyle, existingHighlight, GetHwnd(app), out var outcome))
            {
                if (targetInline != null)
                {
                    ReplaceInlineShape(targetInline, outcome.Ket, outcome.Smiles, outcome.PngBytes, selectNew: true, style: outcome.EffectiveStyle, highlight: existingHighlight);
                }
                else if (targetShape != null)
                {
                    ReplaceShape(targetShape, outcome.Ket, outcome.Smiles, outcome.PngBytes, selectNew: true, style: outcome.EffectiveStyle, highlight: existingHighlight);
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

    private static void InsertMoleculeAsPicture(
        MSWord.Application app,
        string? ket,
        string smiles,
        byte[] pngBytes,
        string? style = null)
    {
        TempFileScope.WithTempFile(pngBytes, "structure", "png", tempFile =>
        {
            var (inlineShapes, _) = ResolveInsertTarget(app);
            var shape = inlineShapes.AddPicture(
                FileName: tempFile,
                LinkToFile: false,
                SaveWithDocument: true);

            shape.AlternativeText = StructureMetadata.FormatAlternativeText(ket, smiles);
            shape.Title = StructureMetadata.FormatTitleWithStyle(smiles, style, null);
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
            var range = oldShape.Range.Duplicate;
            range.Collapse(MSWord.WdCollapseDirection.wdCollapseEnd);

            // Add-Then-Configure-Then-Delete: never lose the user's original shape if AddPicture or metadata fails.
            var newShape = range.InlineShapes.AddPicture(
                FileName: tempFile,
                LinkToFile: false,
                SaveWithDocument: true,
                Range: range);

            var (_, height) = ImageBoundsHelper.GetScaledDimensions(pngBytes, oldWidth, oldWidth, minWidth: oldWidth, maxWidth: oldWidth);
            newShape.Width = oldWidth;
            newShape.Height = height;
            newShape.AlternativeText = StructureMetadata.FormatAlternativeText(newKet, newSmiles);
            newShape.Title = StructureMetadata.FormatTitleWithStyle(newSmiles, style, highlight);
            LockShapeAspectRatio(newShape);

            try { oldShape.Delete(); } catch { }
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

    public static void PasteStructureFromSelectionOrClipboard(MSWord.Application app)
    {
        try
        {
            if (app.Documents.Count == 0)
                app.Documents.Add();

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

    public static string? ExtractStructure(params string?[] texts) =>
        StructureMetadata.ExtractStructure(texts);

    public static string? ExtractSmiles(params string?[] texts) =>
        StructureMetadata.ExtractSmiles(texts);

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
