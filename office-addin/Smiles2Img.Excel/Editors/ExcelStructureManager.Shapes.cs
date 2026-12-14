using System;
using System.Collections.Generic;
using ExcelDna.Integration;
using Microsoft.Office.Core;
using Smiles2Img.Editors;
using Smiles2Img.Excel.Images;
using Smiles2Img.Office;
using Smiles2Img.Rendering;
using Smiles2Img.UI;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel.Editors;

/// <summary>
/// Floating 2D KET canvas shape creation, editing, replacement, selection, and metadata extraction for Excel.
/// </summary>
public static partial class ExcelStructureManager
{
    public static void EditShape(MSExcel.Application app, MSExcel.Shape targetShape)
    {
        try
        {
            if (StructureMetadata.IsMolstar(targetShape.AlternativeText, targetShape.Title))
            {
                ExcelMolstarManager.EditSelectedMolstar(app, targetShape);
                return;
            }

            string? shapeTitle = null, shapeAlt = null;
            try { shapeTitle = targetShape.Title; } catch { }
            try { shapeAlt = targetShape.AlternativeText; } catch { }

            // Formula-bound SMILES2IMG.FLOAT pictures belong to their underlying formula cell;
            // route double-click / Edit Structure through OpenEditor so the cell formula (or its
            // referenced source cell) is edited and conversion-bridge guardrails apply consistently.
            if (!string.IsNullOrEmpty(shapeTitle) && FloatingPictures.TryParseTitle(shapeTitle, out _, out _))
            {
                try
                {
                    if (targetShape.Parent is MSExcel.Worksheet ownerSheet)
                    {
                        var anchorCell = FloatingPictures.Anchor(targetShape);
                        if (anchorCell != null && FloatingPictures.HasFormula(anchorCell))
                        {
                            OpenEditor(ownerSheet, anchorCell.Address);
                            return;
                        }
                    }
                }
                catch { }
            }

            var currentStructure = ExtractStructure(targetShape);
            if (string.IsNullOrEmpty(currentStructure)) return;

            var existingStyle = StructureMetadata.ExtractStyle(shapeTitle, shapeAlt);
            var existingHighlight = StructureMetadata.ExtractHighlight(shapeTitle, shapeAlt);

            if (KetcherResultHelper.TryShowEditDialog(
                    "Canvas",
                    currentStructure!,
                    existingStyle,
                    existingHighlight,
                    ExcelDnaUtil.WindowHandle,
                    out var outcome))
            {
                ReplaceShape(
                    targetShape,
                    outcome.Ket,
                    outcome.Smiles,
                    outcome.PngBytes,
                    selectNew: true,
                    style: outcome.EffectiveStyle,
                    highlight: existingHighlight);
            }
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while editing structure:\n" + ex.Message, ExcelDnaUtil.WindowHandle);
        }
    }

    internal static (float Width, float Height) ComputeFloating2DSize(byte[] pngBytes)
    {
        var (width, height) = ImageBoundsHelper.GetScaledDimensions(
            pngBytes,
            defaultWidth: 240f,
            defaultHeight: 160f,
            scale: 0.45f,
            minWidth: 140f,
            maxWidth: 460f);

        const float maxHeight = 340f;
        if (height > maxHeight && height > 0f)
        {
            width *= maxHeight / height;
            height = maxHeight;
        }

        return (width, height);
    }

    internal static string BuildFloatingFallbackPrompt(
        string? validationWarning,
        bool hasExistingFormula,
        bool fromPaste = false)
    {
        var baseReason = string.IsNullOrWhiteSpace(validationWarning)
            ? "Excel cell formulas only support structures convertible to SMILES (single molecules and simple '>>' reactions)."
            : validationWarning!.Trim();

        var cellNote = hasExistingFormula
            ? "Your existing cell formula will remain unchanged."
            : "The active cell will remain unchanged.";

        var noChoice = fromPaste
            ? "• No — Cancel paste"
            : "• No — Return to Ketcher editor to adjust the structure";

        return $"{baseReason}\n\n" +
               "Insert as a Freeform 2D Picture (KET) floating on the worksheet instead?\n" +
               $"• Yes — Insert as a standalone 2D picture (preserves full KET layout, arrows, text, and R-groups). {cellNote}\n" +
               noChoice;
    }

    public static MSExcel.Shape? InsertFloating2DShape(
        MSExcel.Worksheet sheet,
        MSExcel.Range? anchorCell,
        string? ket,
        string? smiles,
        byte[] pngBytes,
        bool selectNew = true,
        string? style = null,
        string? highlight = null,
        float? overrideLeft = null,
        float? overrideTop = null)
    {
        float left = overrideLeft ?? 48f;
        float top = overrideTop ?? 48f;
        if (!overrideLeft.HasValue && !overrideTop.HasValue && anchorCell != null)
        {
            try
            {
                left = Math.Max(0f, Convert.ToSingle(anchorCell.Left));
                top = Math.Max(0f, Convert.ToSingle(anchorCell.Top));
            }
            catch { }
        }

        var (width, height) = ComputeFloating2DSize(pngBytes);
        var compactKet = !string.IsNullOrWhiteSpace(ket) ? StructureMetadata.CompactKet(ket) : null;
        var cleanSmiles = smiles?.Trim() ?? "";

        return TempFileScope.WithTempFile(pngBytes, "structure", "png", tempFile =>
        {
            var newShape = sheet.Shapes.AddPicture(
                Filename: tempFile,
                LinkToFile: MsoTriState.msoFalse,
                SaveWithDocument: MsoTriState.msoTrue,
                Left: left,
                Top: top,
                Width: width,
                Height: height);

            newShape.AlternativeText = StructureMetadata.FormatAlternativeText(compactKet, cleanSmiles);
            newShape.Title = StructureMetadata.FormatTitleWithStyle(cleanSmiles, style, highlight);
            try { newShape.Placement = MSExcel.XlPlacement.xlFreeFloating; } catch { }
            try { newShape.LockAspectRatio = MsoTriState.msoTrue; } catch { }
            if (selectNew)
                try { newShape.Select(); } catch { }
            return newShape;
        });
    }

    internal static void OpenFloating2DEditor(MSExcel.Application app, MSExcel.Worksheet sheet)
    {
        try
        {
            MSExcel.Range? anchorCell = null;
            float? overrideLeft = null;
            float? overrideTop = null;
            string? selectedText = null;

            var selectedShape = GetSelectedShape(app);
            if (selectedShape != null)
            {
                try
                {
                    overrideLeft = Math.Max(0f, Convert.ToSingle(selectedShape.Left));
                    overrideTop = Math.Max(0f, Convert.ToSingle(selectedShape.Top) + Convert.ToSingle(selectedShape.Height) + 16f);
                }
                catch { }
            }
            else
            {
                try
                {
                    if (app.ActiveCell is MSExcel.Range cell)
                    {
                        anchorCell = cell;
                        string cellFormula = Convert.ToString((object?)cell.Formula) ?? "";
                        if (!cellFormula.StartsWith("=", StringComparison.Ordinal))
                            selectedText = Convert.ToString((object?)cell.Value2);
                    }
                }
                catch { }
            }

            if (KetcherResultHelper.TryShowInsertDialog("Canvas", selectedText, ExcelDnaUtil.WindowHandle, out var outcome))
            {
                InsertFloating2DShape(
                    sheet,
                    anchorCell,
                    outcome.Ket,
                    outcome.Smiles,
                    outcome.PngBytes,
                    selectNew: true,
                    style: outcome.EffectiveStyle,
                    overrideLeft: overrideLeft,
                    overrideTop: overrideTop);
            }
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while inserting freeform 2D structure:\n" + ex.Message, ExcelDnaUtil.WindowHandle);
        }
    }

    public static void ReplaceShape(
        MSExcel.Shape oldShape,
        string? newKet,
        string? newSmiles,
        byte[] pngBytes,
        bool selectNew = true,
        string? style = null,
        string? highlight = null)
    {
        TempFileScope.WithTempFile(pngBytes, "structure", "png", tempFile =>
        {
            var sheet = (MSExcel.Worksheet)oldShape.Parent;
            var oldPlacement = oldShape.Placement;
            var (left, top, newWidth, newHeight) = ImageBoundsHelper.FitReplacementBounds(
                (float)oldShape.Left, (float)oldShape.Top, (float)oldShape.Width, (float)oldShape.Height, pngBytes);

            // Add-Then-Configure-Then-Delete: never lose the user's original shape if AddPicture fails.
            var newShape = sheet.Shapes.AddPicture(
                Filename: tempFile,
                LinkToFile: MsoTriState.msoFalse,
                SaveWithDocument: MsoTriState.msoTrue,
                Left: left,
                Top: top,
                Width: newWidth,
                Height: newHeight);

            newShape.AlternativeText = StructureMetadata.FormatAlternativeText(newKet, newSmiles);
            newShape.Title = StructureMetadata.FormatTitleWithStyle(newSmiles, style, highlight);
            newShape.Placement = oldPlacement;
            newShape.LockAspectRatio = MsoTriState.msoTrue;
            try { oldShape.Delete(); } catch { }
            if (selectNew)
                try { newShape.Select(); } catch { }
        });
    }

    /// <summary>
    /// Zero-Indigo fast check for use inside the Win32 mouse double-click hook thread.
    /// Avoids invoking native cheminformatics parsing while inside WH_MOUSE.
    /// </summary>
    internal static bool HasStructureMetadataFast(MSExcel.Shape shape)
    {
        string? alt = null;
        string? title = null;
        try { alt = shape.AlternativeText; } catch { }
        try { title = shape.Title; } catch { }

        if (StructureMetadata.IsMolstar(alt, title))
            return true;
        if (!string.IsNullOrWhiteSpace(StructureMetadata.ExtractStructure(alt, title)))
            return true;
        if (!string.IsNullOrWhiteSpace(title) && FloatingPictures.TryParseTitle(title, out _, out _))
            return true;
        return false;
    }

    public static string? ExtractStructure(MSExcel.Shape shape)
    {
        string? alt = null;
        string? title = null;
        try { alt = shape.AlternativeText; } catch { }
        try { title = shape.Title; } catch { }

        if (StructureMetadata.IsMolstar(alt, title))
        {
            var meta = MolstarSessionManager.ParseAltText(alt, title);
            return meta != null ? (!string.IsNullOrEmpty(meta.Pdb) ? meta.Pdb : "MOLSTAR") : "MOLSTAR";
        }

        var extracted = StructureMetadata.ExtractStructure(alt, title);
        if (!string.IsNullOrWhiteSpace(extracted))
            return extracted;

        if (!string.IsNullOrWhiteSpace(title) && FloatingPictures.TryParseTitle(title, out var key, out _) && IsLikelySmiles(key))
            return key;

        if (!string.IsNullOrWhiteSpace(alt) && IsLikelySmiles(alt!.Trim()))
            return alt.Trim();

        return null;
    }

    public static string? ExtractSmiles(MSExcel.Shape shape)
    {
        string? title = null;
        string? alt = null;
        try { title = shape.Title; } catch { }
        try { alt = shape.AlternativeText; } catch { }

        var extracted = StructureMetadata.ExtractSmiles(title, alt);
        if (!string.IsNullOrWhiteSpace(extracted))
            return extracted;

        if (!string.IsNullOrWhiteSpace(title) && FloatingPictures.TryParseTitle(title, out var key, out _) && IsLikelySmiles(key))
            return key;

        if (!string.IsNullOrWhiteSpace(alt) && IsLikelySmiles(alt!.Trim()))
            return alt.Trim();

        var structStr = ExtractStructure(shape);
        if (!string.IsNullOrWhiteSpace(structStr))
        {
            var smiles = MoleculeRenderer.TryConvertToSmiles(structStr);
            if (!string.IsNullOrWhiteSpace(smiles))
                return smiles;
        }

        return null;
    }

    internal static List<MSExcel.Shape> GetSelectedShapes(MSExcel.Application app)
    {
        var shapes = new List<MSExcel.Shape>();
        try
        {
            var sel = app.Selection;
            if (sel == null || sel is MSExcel.Range) return shapes;

            if (sel is MSExcel.ShapeRange sr && sr.Count > 0)
            {
                for (int i = 1; i <= sr.Count; i++)
                    shapes.Add(sr.Item(i));
                return shapes;
            }
            if (sel is MSExcel.Shape s)
            {
                shapes.Add(s);
                return shapes;
            }

            try
            {
                var shapeRangeProp = sel!.GetType().InvokeMember("ShapeRange", System.Reflection.BindingFlags.GetProperty, null, sel, null) as MSExcel.ShapeRange;
                if (shapeRangeProp != null && shapeRangeProp.Count > 0)
                {
                    for (int i = 1; i <= shapeRangeProp.Count; i++)
                        shapes.Add(shapeRangeProp.Item(i));
                    return shapes;
                }
            }
            catch { }

            try
            {
                var nameVal = sel!.GetType().InvokeMember("Name", System.Reflection.BindingFlags.GetProperty, null, sel, null);
                string? name = Convert.ToString(nameVal);
                if (!string.IsNullOrEmpty(name) && app.ActiveSheet is MSExcel.Worksheet ws)
                    shapes.Add(ws.Shapes.Item(name!));
            }
            catch { }
        }
        catch { }
        return shapes;
    }

    internal static MSExcel.Shape? GetSelectedShape(MSExcel.Application app)
    {
        var selected = GetSelectedShapes(app);
        return selected.Count > 0 ? selected[0] : null;
    }
}
