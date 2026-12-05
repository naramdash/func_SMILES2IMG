using System;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Logging;
using Microsoft.Office.Core;
using Smiles2Img.Rendering;
using Smiles2Img.Network;
using Smiles2Img.Editors;
using Smiles2Img.UI;
using Smiles2Img.Office;
using Smiles2Img.Excel.Images;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel.Editors;

/// <summary>
/// Handles Excel worksheet formula cell resolution, KET canvas shape creation/replacement,
/// and structure/SMILES extraction.
/// </summary>
public static partial class KetcherEditor
{
    private static readonly Regex FormulaRefPattern = new(
        @"(?<func>SMILES[A-Z0-9_.]*|KET[A-Z0-9_.]*|INCHI[A-Z0-9_.]*|NAME2(?:IMG(?:\.FLOAT)?|SMILES))\s*\(\s*(?:(?<literal>""(?:""""|[^""])*""(?:\s*&\s*""(?:""""|[^""])*"")*)|(?<ref>(?:'[^']+'!)?[^,)\s]+))",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex FormulaStringChunkPattern = new(
        @"""((?:""""|[^""])*)""",
        RegexOptions.Compiled);

    internal static bool IsMultiCellRange(MSExcel.Range range)
    {
        try
        {
            return Convert.ToDouble(range.CountLarge) > 1.0;
        }
        catch
        {
            return false;
        }
    }

    public static void EditSelectedMolecule(MSExcel.Application app)
    {
        var shape = GetSelectedShape(app);
        if (shape != null)
        {
            if (StructureMetadata.IsMolstar(shape.AlternativeText, shape.Title))
            {
                ExcelMolstarManager.EditSelectedMolstar(app, shape);
                return;
            }

            var structStr = ExtractStructure(shape);
            if (!string.IsNullOrEmpty(structStr))
            {
                EditShape(app, shape);
                return;
            }

            DialogHelper.ShowInfo("The selected object is not a SMILES or KET molecular structure image.", ExcelDnaUtil.WindowHandle);
            return;
        }

        if (app.ActiveCell is MSExcel.Range cell)
        {
            var sheet = (MSExcel.Worksheet)app.ActiveSheet;
            OpenEditor(sheet, cell.Address, StructureFormatPreference.Auto);
        }
    }

    public static void EditShape(MSExcel.Application app, MSExcel.Shape targetShape)
    {
        try
        {
            if (StructureMetadata.IsMolstar(targetShape.AlternativeText, targetShape.Title))
            {
                ExcelMolstarManager.EditSelectedMolstar(app, targetShape);
                return;
            }

            var currentStructure = ExtractStructure(targetShape);
            if (string.IsNullOrEmpty(currentStructure)) return;

            using var form = KetcherForm.Rent("Canvas", currentStructure ?? "");
            var result = DialogHelper.ShowModalDialog(form, ExcelDnaUtil.WindowHandle);

            if (result == DialogResult.OK && (!string.IsNullOrWhiteSpace(form.ResultKet) || !string.IsNullOrWhiteSpace(form.ResultSmiles)))
            {
                var newKet = form.ResultKet;
                var newSmiles = form.ResultSmiles?.Trim() ?? "";
                var newPngBytes = StructureMetadata.ResolvePngBytes(form, newKet, newSmiles);
                if (newPngBytes == null) return;

                ReplaceShape(targetShape, newKet, newSmiles, newPngBytes);
            }
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while editing structure:\n" + ex.Message, ExcelDnaUtil.WindowHandle);
        }
    }

    public static void InsertCanvasMolecule(MSExcel.Application app)
    {
        try
        {
            if (app.ActiveSheet is not MSExcel.Worksheet sheet) return;

            using var form = KetcherForm.Rent("Canvas", "");
            var result = DialogHelper.ShowModalDialog(form, ExcelDnaUtil.WindowHandle);

            if (result == DialogResult.OK && (!string.IsNullOrWhiteSpace(form.ResultKet) || !string.IsNullOrWhiteSpace(form.ResultSmiles)))
            {
                var newKet = form.ResultKet;
                var newSmiles = form.ResultSmiles?.Trim() ?? "";
                var newPngBytes = StructureMetadata.ResolvePngBytes(form, newKet, newSmiles);
                if (newPngBytes == null) return;

                InsertCanvasShapeOnSheet(app, sheet, newKet, newSmiles, newPngBytes);
            }
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while inserting canvas structure:\n" + ex.Message, ExcelDnaUtil.WindowHandle);
        }
    }

    private static void InsertCanvasShapeOnSheet(
        MSExcel.Application app, MSExcel.Worksheet sheet, string? ket, string? smiles, byte[] pngBytes, MSExcel.Range? anchorCell = null)
    {
        StructureMetadata.WithTempFile(pngBytes, "structure", "png", tempFile =>
        {
            float left = 100f;
            float top = 100f;
            var targetCell = anchorCell ?? (app.ActiveCell as MSExcel.Range);
            if (targetCell != null)
            {
                left = (float)Convert.ToDouble(targetCell.Left);
                top = (float)Convert.ToDouble(targetCell.Top);
            }

            var (width, height) = StructureMetadata.GetScaledDimensions(pngBytes, 300f, 200f, minWidth: 200f, maxWidth: 400f);

            var shape = sheet.Shapes.AddPicture(
                Filename: tempFile,
                LinkToFile: MsoTriState.msoFalse,
                SaveWithDocument: MsoTriState.msoTrue,
                Left: left,
                Top: top,
                Width: width,
                Height: height);

            shape.AlternativeText = StructureMetadata.FormatAlternativeText(ket, smiles);
            shape.Title = StructureMetadata.FormatTitle(smiles, "Molecule Canvas");
            shape.Placement = MSExcel.XlPlacement.xlMoveAndSize;
            shape.LockAspectRatio = MsoTriState.msoTrue;
            shape.Select();
        });
    }

    public static void ReplaceShape(MSExcel.Shape oldShape, string? newKet, string? newSmiles, byte[] pngBytes, bool selectNew = true)
    {
        StructureMetadata.WithTempFile(pngBytes, "structure", "png", tempFile =>
        {
            var sheet = (MSExcel.Worksheet)oldShape.Parent;
            var oldPlacement = oldShape.Placement;
            var (left, top, newWidth, newHeight) = StructureMetadata.FitReplacementBounds(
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
            newShape.Title = StructureMetadata.FormatTitle(newSmiles);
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

    public static string? ExtractSmilesFromCell(MSExcel.Range cell, bool allowPlainTextNameLookup = true)
    {
        try
        {
            if (cell == null) return null;
            if (IsMultiCellRange(cell))
            {
                try { cell = (MSExcel.Range)cell.Cells[1, 1]; } catch { }
            }

            string formula = Convert.ToString((object?)cell.Formula) ?? "";
            string val = Convert.ToString((object?)cell.Value2)?.Trim() ?? "";

            if (TryResolveFormulaArgument(cell, formula, out _, out var rawData, out _) && !string.IsNullOrEmpty(rawData))
            {
                var smiles = MoleculeRenderer.TryConvertToSmiles(rawData);
                return !string.IsNullOrEmpty(smiles) ? smiles : rawData;
            }

            if (!string.IsNullOrEmpty(val))
            {
                val = val.Trim().Trim('"', '\'');
                if (IsLikelySmiles(val))
                    return val;

                if (MoleculeRenderer.IsInchi(val))
                    return MoleculeRenderer.NormalizeInchi(val);

                if (MoleculeRenderer.IsKet(val))
                {
                    var smiles = MoleculeRenderer.TryConvertToSmiles(val);
                    if (!string.IsNullOrEmpty(smiles)) return smiles;
                    return val;
                }

                // Check common drug / substance name (e.g. "Aspirin", "Ethanol")
                var resolvedSmiles = allowPlainTextNameLookup ? PubChemResolver.ResolveNameToSmiles(val) : null;
                if (!string.IsNullOrEmpty(resolvedSmiles))
                    return resolvedSmiles;
            }
        }
        catch { }

        return null;
    }

    public static string? ExtractKetFromCell(MSExcel.Range cell)
    {
        try
        {
            if (cell == null) return null;
            if (IsMultiCellRange(cell))
            {
                try { cell = (MSExcel.Range)cell.Cells[1, 1]; } catch { }
            }

            string formula = Convert.ToString((object?)cell.Formula) ?? "";
            string val = Convert.ToString((object?)cell.Value2) ?? "";

            if (TryResolveFormulaArgument(cell, formula, out _, out var rawData, out _) && !string.IsNullOrEmpty(rawData))
            {
                var ket = MoleculeRenderer.TryConvertToKet(rawData);
                return !string.IsNullOrEmpty(ket) ? ket : rawData;
            }

            if (!string.IsNullOrEmpty(val))
            {
                return MoleculeRenderer.TryConvertToKet(val);
            }
        }
        catch { }

        return null;
    }

    internal static MSExcel.Shape? GetSelectedShape(MSExcel.Application app)
    {
        try
        {
            var sel = app.Selection;
            if (sel == null || sel is MSExcel.Range) return null;

            if (sel is MSExcel.ShapeRange sr && sr.Count > 0) return sr.Item(1);
            if (sel is MSExcel.Shape s) return s;

            try
            {
                var shapeRangeProp = sel!.GetType().InvokeMember("ShapeRange", System.Reflection.BindingFlags.GetProperty, null, sel, null) as MSExcel.ShapeRange;
                if (shapeRangeProp != null && shapeRangeProp.Count > 0)
                    return shapeRangeProp.Item(1);
            }
            catch { }

            try
            {
                var nameVal = sel!.GetType().InvokeMember("Name", System.Reflection.BindingFlags.GetProperty, null, sel, null);
                string? name = Convert.ToString(nameVal);
                if (!string.IsNullOrEmpty(name) && app.ActiveSheet is MSExcel.Worksheet ws)
                    return ws.Shapes.Item(name!);
            }
            catch { }
        }
        catch { }
        return null;
    }

    private static void OnSheetBeforeDoubleClick(object sh, MSExcel.Range target, ref bool cancel)
    {
        if (isEditing) return;
        try
        {
            var cell = (MSExcel.Range)target.Cells[1, 1];
            string formula = Convert.ToString((object?)cell.Formula) ?? "";

            if (!string.IsNullOrEmpty(formula) && IsImageFormulaName(formula))
            {
                cancel = true;
                var address = cell.Address;
                var sheet = (MSExcel.Worksheet)sh;
                isEditing = true;
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try { OpenEditor(sheet, address, StructureFormatPreference.Auto); }
                    finally { isEditing = false; }
                });
            }
        }
        catch (Exception ex)
        {
            isEditing = false;
            LogDisplay.WriteLine("Ketcher double-click error: " + ex.Message);
        }
    }

    internal static void OpenEditor(MSExcel.Worksheet sheet, string address, StructureFormatPreference preference = StructureFormatPreference.Auto)
    {
        try
        {
            var cell = (MSExcel.Range)sheet.Range[address];
            string formula = Convert.ToString((object?)cell.Formula) ?? "";
            string val = Convert.ToString((object?)cell.Value2) ?? "";

            var targetCellToWrite = cell;
            var initialSmiles = "";
            var isFormulaLiteral = false;
            bool isInchiFunction = preference == StructureFormatPreference.InChI ||
                (preference == StructureFormatPreference.Auto && formula.IndexOf("INCHI2IMG", StringComparison.OrdinalIgnoreCase) >= 0);
            bool isKetFunction = preference == StructureFormatPreference.Ket ||
                (preference == StructureFormatPreference.Auto && formula.IndexOf("KET2IMG", StringComparison.OrdinalIgnoreCase) >= 0);

            if (TryResolveFormulaArgument(cell, formula, out var resolvedTargetCell, out var extractedArg, out isFormulaLiteral))
            {
                targetCellToWrite = resolvedTargetCell;
                initialSmiles = extractedArg ?? "";
            }
            else
            {
                initialSmiles = val;
            }

            using var form = KetcherForm.Rent(targetCellToWrite.Address, initialSmiles);
            var result = DialogHelper.ShowModalDialog(form, ExcelDnaUtil.WindowHandle);

            if (result == DialogResult.OK && (!string.IsNullOrWhiteSpace(form.ResultSmiles) || !string.IsNullOrWhiteSpace(form.ResultKet)))
            {
                var newSmiles = form.ResultSmiles?.Trim();
                var newKet = form.ResultKet?.Trim();
                if (!string.IsNullOrEmpty(newKet))
                {
                    newKet = StructureMetadata.CompactKet(newKet);
                }

                // If user selected SMILES mode but Ketcher couldn't generate SMILES (e.g. multi-component reaction canvas), fallback to KET
                if (!isKetFunction && !isInchiFunction && string.IsNullOrEmpty(newSmiles) && !string.IsNullOrEmpty(newKet))
                {
                    isKetFunction = true;
                }

                string? dataToWrite;
                if (isInchiFunction)
                {
                    dataToWrite = MoleculeRenderer.TryConvertToInchi(newSmiles) ?? newSmiles;
                }
                else if (isKetFunction)
                {
                    dataToWrite = !string.IsNullOrEmpty(newKet) ? newKet : newSmiles;
                }
                else
                {
                    dataToWrite = newSmiles;
                }

                if (string.IsNullOrEmpty(dataToWrite)) return;

                bool preserveFloat = formula.IndexOf(".FLOAT", StringComparison.OrdinalIgnoreCase) >= 0;
                bool useFloat = preserveFloat || CellImages.NativeImagesUnsupported;
                var funcName = isInchiFunction
                    ? (useFloat ? "INCHI2IMG.FLOAT" : "INCHI2IMG")
                    : (isKetFunction
                        ? (useFloat ? "KET2IMG.FLOAT" : "KET2IMG")
                        : (useFloat ? "SMILES2IMG.FLOAT" : "SMILES2IMG"));

                if (targetCellToWrite != cell)
                {
                    targetCellToWrite.Value2 = dataToWrite;
                    var updatedFormula = FormulaRefPattern.Replace(formula, m =>
                    {
                        var refText = m.Groups["ref"].Success ? m.Groups["ref"].Value : targetCellToWrite.Address;
                        return $"{funcName}({refText}";
                    }, 1);
                    if (formula.IndexOf("2IMG", StringComparison.OrdinalIgnoreCase) >= 0) cell.Formula = updatedFormula;
                }
                else if (isFormulaLiteral)
                {
                    if (!TryBuildFormulaStringExpression(dataToWrite!, out var expr)) return;
                    var updatedFormula = FormulaRefPattern.Replace(formula, _ => $"{funcName}({expr}", 1);
                    if (formula.IndexOf("2IMG", StringComparison.OrdinalIgnoreCase) >= 0) cell.Formula = updatedFormula;
                }
                else
                {
                    if (!TryBuildFormulaStringExpression(dataToWrite!, out var expr)) return;

                    try
                    {
                        if (string.IsNullOrEmpty(formula) && targetCellToWrite == cell)
                        {
                            if (Convert.ToDouble(cell.RowHeight) < 85) cell.RowHeight = 95;
                            if (Convert.ToDouble(cell.ColumnWidth) < 16) cell.ColumnWidth = 20;
                        }
                    }
                    catch { }

                    cell.Formula = $"={funcName}({expr})";
                }
            }
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while launching editor: " + ex.Message, ExcelDnaUtil.WindowHandle);
        }
    }

    private static bool TryResolveFormulaArgument(
        MSExcel.Range cell,
        string formula,
        out MSExcel.Range targetCell,
        out string? rawData,
        out bool isLiteral)
    {
        targetCell = cell;
        rawData = null;
        isLiteral = false;

        if (string.IsNullOrEmpty(formula) ||
            (formula.IndexOf("SMILES", StringComparison.OrdinalIgnoreCase) < 0 &&
             formula.IndexOf("KET", StringComparison.OrdinalIgnoreCase) < 0 &&
             formula.IndexOf("INCHI", StringComparison.OrdinalIgnoreCase) < 0 &&
             formula.IndexOf("NAME2", StringComparison.OrdinalIgnoreCase) < 0))
        {
            return false;
        }

        var match = FormulaRefPattern.Match(formula);
        if (!match.Success) return false;

        if (match.Groups["literal"].Success)
        {
            isLiteral = true;
            rawData = ParseFormulaStringExpression(match.Groups["literal"].Value).Trim();
        }
        else if (match.Groups["ref"].Success)
        {
            var refAddr = match.Groups["ref"].Value;
            try
            {
                var sheet = (MSExcel.Worksheet)cell.Parent;
                var app = (MSExcel.Application)sheet.Application;
                MSExcel.Range refCell = ResolveSingleRefCell(app, sheet, refAddr);
                targetCell = refCell;
                rawData = (Convert.ToString(refCell.Value2) ?? "").Trim();
            }
            catch
            {
                targetCell = cell;
            }
        }

        if (!string.IsNullOrWhiteSpace(rawData) &&
            formula.IndexOf("NAME2", StringComparison.OrdinalIgnoreCase) >= 0)
        {
            rawData = PubChemResolver.ResolveNameToSmiles(rawData) ?? rawData;
        }

        return true;
    }

    /// <summary>
    /// Formats a string as a valid Excel formula string expression.
    /// Splits payloads longer than 240 characters into concatenated "..."&amp;"..." chunks to comply
    /// with Excel's 255-character per-literal limit while enforcing Excel's 8,192-character formula cap.
    /// </summary>
    internal static bool TryBuildFormulaStringExpression(string data, out string expression, bool showWarning = true)
    {
        const int maxChunkRawLength = 240;
        const int maxExpressionLength = 8000;

        if (data.Length <= maxChunkRawLength)
        {
            expression = "\"" + data.Replace("\"", "\"\"") + "\"";
            return expression.Length <= maxExpressionLength;
        }

        var sb = new System.Text.StringBuilder(data.Length + (data.Length / maxChunkRawLength) * 4 + 16);
        int offset = 0;
        while (offset < data.Length)
        {
            if (offset > 0) sb.Append('&');
            int len = Math.Min(maxChunkRawLength, data.Length - offset);
            sb.Append('"');
            sb.Append(data.Substring(offset, len).Replace("\"", "\"\""));
            sb.Append('"');
            offset += len;
        }

        expression = sb.ToString();
        if (expression.Length <= maxExpressionLength) return true;

        if (showWarning)
        {
            DialogHelper.ShowWarning(
                "The molecular structure exceeds Excel's 8,192-character formula limit.\nConsider simplifying the structure or referencing another cell.",
                ExcelDnaUtil.WindowHandle);
        }
        return false;
    }

    internal static string ParseFormulaStringExpression(string literalExpression)
    {
        if (string.IsNullOrEmpty(literalExpression)) return "";
        var sb = new System.Text.StringBuilder(literalExpression.Length);
        foreach (Match m in FormulaStringChunkPattern.Matches(literalExpression))
            sb.Append(m.Groups[1].Value.Replace("\"\"", "\""));
        return sb.ToString();
    }

    private static bool IsImageFormulaName(string formula) =>
        formula.IndexOf("SMILES2IMG", StringComparison.OrdinalIgnoreCase) >= 0 ||
        formula.IndexOf("KET2IMG", StringComparison.OrdinalIgnoreCase) >= 0 ||
        formula.IndexOf("INCHI2IMG", StringComparison.OrdinalIgnoreCase) >= 0 ||
        formula.IndexOf("NAME2IMG", StringComparison.OrdinalIgnoreCase) >= 0;

    private static MSExcel.Range ResolveSingleRefCell(MSExcel.Application app, MSExcel.Worksheet sheet, string refAddr)
    {
        var refCell = refAddr.Contains("!") ? (MSExcel.Range)app.Range[refAddr] : (MSExcel.Range)sheet.Range[refAddr];
        return IsMultiCellRange(refCell) ? (MSExcel.Range)refCell.Cells[1, 1] : refCell;
    }

    internal static bool IsLikelySmiles(string text)
        => MoleculeRenderer.IsLikelySmiles(text);
}
