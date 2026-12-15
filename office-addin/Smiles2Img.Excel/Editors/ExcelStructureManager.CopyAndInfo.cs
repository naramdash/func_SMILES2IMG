using System;
using System.Globalization;
using ExcelDna.Integration;
using Smiles2Img.Excel.Formulas;
using Smiles2Img.Network;
using Smiles2Img.Office;
using Smiles2Img.Rendering;
using Smiles2Img.UI;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel.Editors;

public static partial class ExcelStructureManager
{
    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Copy SMILES")]
    public static void CopySelectedMoleculeSmilesCommand()
    {
        try
        {
            var app = (MSExcel.Application)ExcelDnaUtil.Application;
            var targetShape = GetSelectedShape(app);
            string? smiles = targetShape != null
                ? ExtractSmiles(targetShape)
                : (app.ActiveCell is MSExcel.Range cell ? ExtractSmilesFromCell(cell) : null);

            MoleculeActionHelper.CopySmiles(smiles, "No SMILES structure found in selected cell or object.");
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning("SMILES", "Error copying SMILES: " + ex.Message);
        }
    }

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Copy InChI")]
    public static void CopySelectedMoleculeInchiCommand()
    {
        try
        {
            var app = (MSExcel.Application)ExcelDnaUtil.Application;
            var targetShape = GetSelectedShape(app);
            string? targetData = targetShape != null
                ? (ExtractSmiles(targetShape) ?? ExtractStructure(targetShape))
                : (app.ActiveCell is MSExcel.Range cell ? (ExtractSmilesFromCell(cell) ?? ExtractKetFromCell(cell)) : null);

            MoleculeActionHelper.CopyInchi(targetData, "Could not generate InChI from selected cell or object.");
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning("InChI", "Error copying InChI: " + ex.Message);
        }
    }

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Copy ChemDraw XML (CDXML)")]
    public static void CopySelectedMoleculeCdxmlCommand()
    {
        try
        {
            var app = (MSExcel.Application)ExcelDnaUtil.Application;
            var targetShape = GetSelectedShape(app);
            string? targetData = targetShape != null
                ? (ExtractStructure(targetShape) ?? ExtractSmiles(targetShape))
                : (app.ActiveCell is MSExcel.Range cell ? (ExtractSmilesFromCell(cell) ?? ExtractKetFromCell(cell)) : null);

            MoleculeActionHelper.CopyCdxml(targetData, "Could not generate ChemDraw XML (CDXML) from the selected cell or object.");
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning("ChemDraw XML (CDXML)", "Error copying CDXML: " + ex.Message);
        }
    }

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Copy Canvas Data (KET)")]
    public static void CopySelectedMoleculeKetCommand()
    {
        try
        {
            var app = (MSExcel.Application)ExcelDnaUtil.Application;
            var targetShape = GetSelectedShape(app);
            if (targetShape != null)
            {
                MoleculeActionHelper.CopyKet(ExtractStructure(targetShape), "No canvas structure found in selected cell or object.");
            }
            else if (app.ActiveCell is MSExcel.Range cell)
            {
                var ket = ExtractKetFromCell(cell);
                if (!string.IsNullOrEmpty(ket))
                    MoleculeActionHelper.CopyKet(ket, "No canvas structure found in selected cell or object.", alreadyKet: true);
                else
                    MoleculeActionHelper.CopyKet(ExtractSmilesFromCell(cell), "No canvas structure found in selected cell or object.");
            }
            else
            {
                MoleculeNotification.NotifyWarning("Canvas Data (KET)", "No canvas structure found in selected cell or object.");
            }
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning("Canvas Data (KET)", "Error copying canvas data: " + ex.Message);
        }
    }

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Copy as Vector SVG")]
    public static void CopySelectedMoleculeSvgCommand()
    {
        try
        {
            var (targetData, style, highlight) = GetGraphicSelection(resolvePubChem: true);
            MoleculeActionHelper.CopySvgWithStyle(targetData, style, highlight, "Could not render SVG from the selected cell or object.");
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning("Copy SVG", "Error copying SVG: " + ex.Message);
        }
    }

    [ExcelCommand(Name = "CopySelectedMoleculePngCommand")]
    public static void CopySelectedMoleculePngCommand()
    {
        try
        {
            var (targetData, style, highlight) = GetGraphicSelection(resolvePubChem: false);
            MoleculeActionHelper.CopyPngImage(targetData, style, highlight, "Could not render PNG from the selected cell or object.");
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning("PNG Image", "Error copying PNG: " + ex.Message);
        }
    }

    private static (string? Structure, string? Style, string? Highlight) GetGraphicSelection(bool resolvePubChem)
    {
        var app = (MSExcel.Application)ExcelDnaUtil.Application;
        var shape = GetSelectedShape(app);
        if (shape != null)
        {
            var targetData = ExtractStructure(shape) ?? ExtractSmiles(shape);
            string? title = null, alt = null;
            try { title = shape.Title; } catch { }
            try { alt = shape.AlternativeText; } catch { }
            return (targetData, StructureMetadata.ExtractStyle(title, alt), StructureMetadata.ExtractHighlight(title, alt));
        }

        if (app.ActiveCell is MSExcel.Range cell)
        {
            var targetData = ExtractKetFromCell(cell, resolvePubChem) ?? ExtractSmilesFromCell(cell, resolvePubChem: resolvePubChem);
            string? style = null, highlight = null;
            if (app.ActiveSheet is MSExcel.Worksheet sheet)
                TryExtractCellStyleAndHighlight(sheet, cell, out style, out highlight);
            return (targetData, style, highlight);
        }

        return (null, null, null);
    }

    [ExcelCommand(Name = "CopySelectedMoleculeCasCommand")]
    public static void CopySelectedMoleculeCasCommand() => MoleculeActionHelper.CopyCasNumber(GetExcelMoleculeInfo);

    public static MoleculeInfo? GetSelectedMoleculeInfo(MSExcel.Application app, bool resolvePubChem = false)
    {
        var targetShape = GetSelectedShape(app);
        string? targetData = null;

        if (targetShape != null)
        {
            var molstarInfo = MoleculeActionHelper.TryResolveMolstarInfo(targetShape.AlternativeText, targetShape.Title, resolvePubChem);
            if (molstarInfo != null) return molstarInfo;
            targetData = ExtractSmiles(targetShape) ?? ExtractStructure(targetShape);
        }
        else
        {
            MSExcel.Range? cell = null;
            try { cell = app.ActiveCell as MSExcel.Range; } catch { }
            if (cell == null)
            {
                try { cell = app.Selection as MSExcel.Range; } catch { }
            }
            if (cell != null)
            {
                if (IsMultiCellRange(cell))
                {
                    try { cell = (MSExcel.Range)cell.Cells[1, 1]; } catch { }
                }
                targetData = ExtractSmilesFromCell(cell, allowPlainTextNameLookup: true, resolvePubChem: resolvePubChem)
                             ?? ExtractKetFromCell(cell, resolvePubChem);
            }
        }

        return string.IsNullOrEmpty(targetData) ? null : CompoundInfoResolver.TryGetMoleculeInfo(targetData, resolvePubChem);
    }

    private static MoleculeInfo? GetExcelMoleculeInfo(bool resolvePubChem) =>
        GetSelectedMoleculeInfo((MSExcel.Application)ExcelDnaUtil.Application, resolvePubChem);

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Copy Substance Name")]
    public static void CopySelectedSubstanceNameCommand() =>
        MoleculeActionHelper.CopySubstanceName(GetExcelMoleculeInfo, "Could not resolve substance name from selected cell or object.");

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Copy Chemical Formula")]
    public static void CopySelectedFormulaCommand() =>
        MoleculeActionHelper.CopyFormula(GetExcelMoleculeInfo, "Could not compute chemical formula from selected cell or object.", copiedTitle: "Formula");

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Copy Molecular Weight")]
    public static void CopySelectedMolecularWeightCommand() =>
        MoleculeActionHelper.CopyMolecularWeight(GetExcelMoleculeInfo, "Could not compute molecular weight from selected cell or object.");

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Copy InChIKey")]
    public static void CopySelectedInchiKeyCommand() =>
        MoleculeActionHelper.CopyInchiKey(GetExcelMoleculeInfo, "Could not generate InChIKey from selected cell or object.");

    [ExcelCommand(Name = "CopySelectedAllSummaryCommand", MenuName = "func_SMILES2IMG", MenuText = "Copy All Summary")]
    public static void CopySelectedAllSummaryCommand() =>
        MoleculeActionHelper.CopySummary(GetExcelMoleculeInfo, MoleculeSummaryFormat.ExcelTsvWithHeader, "Molecule Info", "Copied summary", "Could not retrieve molecule info from selected cell or object.", "molecule summary");

    [ExcelCommand(Name = "CopySelectedTsvRowCommand", MenuName = "func_SMILES2IMG", MenuText = "Copy as Excel Row (TSV Columns)")]
    public static void CopySelectedTsvRowCommand() =>
        MoleculeActionHelper.CopySummary(GetExcelMoleculeInfo, MoleculeSummaryFormat.ExcelTsvRow, "Excel Row (TSV)", "Copied row", "Could not retrieve molecule info from selected cell or object.", "TSV row");

    [ExcelCommand(Name = "CopySelectedMultiLineCommand", MenuName = "func_SMILES2IMG", MenuText = "Copy as Multi-Line List")]
    public static void CopySelectedMultiLineCommand() =>
        MoleculeActionHelper.CopySummary(GetExcelMoleculeInfo, MoleculeSummaryFormat.MultiLine, "Multi-Line List", "Copied list", "Could not retrieve molecule info from selected cell or object.", "multi-line list");

    [ExcelCommand(Name = "CopySelectedMarkdownCommand", MenuName = "func_SMILES2IMG", MenuText = "Copy as Markdown Table")]
    public static void CopySelectedMarkdownCommand() =>
        MoleculeActionHelper.CopySummary(GetExcelMoleculeInfo, MoleculeSummaryFormat.MarkdownTable, "Markdown Table", "Copied table", "Could not retrieve molecule info from selected cell or object.", "markdown table");

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Molecule Info (Name, MW & Formula)...")]
    public static void CopySelectedMoleculeInfoCommand() =>
        MoleculeActionHelper.ShowMoleculeInfoDialog(
            GetExcelMoleculeInfo,
            ExcelDnaUtil.WindowHandle,
            "Cannot retrieve formula/molecular weight for the selected cell or image.\nPlease select a molecular structure cell or image.");

    private static string EvaluateExcelArgAsString(MSExcel.Worksheet sheet, string rawArg, bool allowEvaluation = true)
    {
        if (string.IsNullOrWhiteSpace(rawArg)) return "";
        if (ExcelFormulaRewriter.TryUnquoteExcelString(rawArg, out var literal))
            return literal.Trim();
        try
        {
            object? evaluated;
            if (allowEvaluation)
                evaluated = sheet.Evaluate("=" + rawArg);
            else if (ExcelFormulaRewriter.IsSingleCellReference(rawArg))
                evaluated = ResolveSingleRefCell((MSExcel.Application)sheet.Application, sheet, rawArg).Value2;
            else
                return "";
            if (evaluated is string s) return s.Trim();
            if (evaluated is double d) return d.ToString(CultureInfo.InvariantCulture);
            if (evaluated is MSExcel.Range rng)
            {
                var v = rng.Value2;
                if (v is string rs) return rs.Trim();
                if (v != null) return Convert.ToString(v, CultureInfo.InvariantCulture)?.Trim() ?? "";
            }
        }
        catch { }
        return "";
    }

    private static bool TryExtractCellStyleAndHighlight(
        MSExcel.Worksheet sheet,
        MSExcel.Range cell,
        out string styleText,
        out string highlightText,
        bool allowEvaluation = true)
    {
        styleText = "";
        highlightText = "";
        try
        {
            if (IsMultiCellRange(cell))
                cell = (MSExcel.Range)cell.Cells[1, 1];
            string formula = Convert.ToString((object?)cell.Formula) ?? "";
            if (!ExcelFormulaRewriter.TryExtractTopLevelArgs(formula, out _, out _, out var arg2, out var arg3))
                return false;

            styleText = EvaluateExcelArgAsString(sheet, arg2, allowEvaluation);
            highlightText = EvaluateExcelArgAsString(sheet, arg3, allowEvaluation);
            return true;
        }
        catch
        {
            return false;
        }
    }
}
