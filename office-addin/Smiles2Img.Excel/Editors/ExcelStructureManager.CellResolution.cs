using System;
using System.Text;
using System.Text.RegularExpressions;
using ExcelDna.Integration;
using Smiles2Img.Excel.Formulas;
using Smiles2Img.Network;
using Smiles2Img.Rendering;
using Smiles2Img.UI;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel.Editors;

/// <summary>
/// Excel worksheet cell structure/SMILES/KET resolution, formula-argument parsing,
/// and chunked Excel formula string literal formatting.
/// </summary>
public static partial class ExcelStructureManager
{
    private static readonly Regex FormulaRefPattern = new(
        @"(?<func>SMILES[A-Z0-9_.]*|INCHI2(?:SMILES|INCHIKEY)|NAME2(?:SMILES|CAS)|CAS2(?:SMILES|NAME))\s*\(\s*(?:(?<literal>""(?:""""|[^""])*""(?:\s*&\s*""(?:""""|[^""])*"")*)|(?<ref>(?:'[^']+'!)?[^,)\s]+))",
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

    public static string? ExtractSmilesFromCell(MSExcel.Range cell, bool allowPlainTextNameLookup = true, bool resolvePubChem = true)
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

            if (TryResolveFormulaArgument(cell, formula, out _, out var rawData, out _, resolvePubChem) && !string.IsNullOrEmpty(rawData))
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

                if (MoleculeRenderer.IsCdxml(val))
                {
                    var smiles = MoleculeRenderer.TryConvertToSmiles(val);
                    if (!string.IsNullOrEmpty(smiles)) return smiles;
                }

                if (MoleculeRenderer.IsKet(val))
                {
                    var smiles = MoleculeRenderer.TryConvertToSmiles(val);
                    if (!string.IsNullOrEmpty(smiles)) return smiles;
                    return val;
                }

                // Check common drug / substance name (e.g. "Aspirin", "Ethanol")
                var resolvedSmiles = allowPlainTextNameLookup
                    ? (resolvePubChem ? PubChemResolver.ResolveNameToSmiles(val) : PubChemResolver.ResolveNameToSmilesOffline(val))
                    : null;
                if (!string.IsNullOrEmpty(resolvedSmiles))
                    return resolvedSmiles;
            }
        }
        catch { }

        return null;
    }

    public static string? ExtractKetFromCell(MSExcel.Range cell) => ExtractKetFromCell(cell, resolvePubChem: true);

    private static string? ExtractKetFromCell(MSExcel.Range cell, bool resolvePubChem)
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

            if (TryResolveFormulaArgument(cell, formula, out _, out var rawData, out _, resolvePubChem) && !string.IsNullOrEmpty(rawData))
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

    private static bool TryResolveFormulaArgument(
        MSExcel.Range cell,
        string formula,
        out MSExcel.Range targetCell,
        out string? rawData,
        out bool isLiteral,
        bool resolvePubChem = true)
    {
        targetCell = cell;
        rawData = null;
        isLiteral = false;

        if (string.IsNullOrEmpty(formula) ||
            (formula.IndexOf("SMILES", StringComparison.OrdinalIgnoreCase) < 0 &&
             formula.IndexOf("INCHI", StringComparison.OrdinalIgnoreCase) < 0 &&
             formula.IndexOf("NAME2", StringComparison.OrdinalIgnoreCase) < 0 &&
             formula.IndexOf("CAS2", StringComparison.OrdinalIgnoreCase) < 0))
        {
            return false;
        }

        // Support composed image formulas such as =SMILES2IMG(INCHI2SMILES(A2), "theme=bw"),
        // =SMILES2IMG(NAME2SMILES(A2)), or =SMILES2IMG(CAS2SMILES(A2)) for read-only Copy / Info / Style preview.
        if (ExcelFormulaRewriter.TryExtractTopLevelArgs(formula, out _, out var topArg1, out _, out _) &&
            ExcelFormulaRewriter.TryUnwrapNestedBridgeCall(topArg1, out var bridgeFunc, out var innerArg))
        {
            string? innerRaw = null;
            if (innerArg.StartsWith("\"", StringComparison.Ordinal))
            {
                innerRaw = ParseFormulaStringExpression(innerArg).Trim();
            }
            else if (resolvePubChem || ExcelFormulaRewriter.IsSingleCellReference(innerArg))
            {
                try
                {
                    var sheet = (MSExcel.Worksheet)cell.Parent;
                    var app = (MSExcel.Application)sheet.Application;
                    var refCell = ResolveSingleRefCell(app, sheet, innerArg);
                    innerRaw = (Convert.ToString(refCell.Value2) ?? "").Trim();
                }
                catch when (resolvePubChem)
                {
                    try
                    {
                        var sheet = (MSExcel.Worksheet)cell.Parent;
                        innerRaw = EvaluateExcelArgAsString(sheet, innerArg);
                    }
                    catch { }
                }
                catch { }
            }

            if (!string.IsNullOrWhiteSpace(innerRaw))
            {
                if (bridgeFunc.Equals("CAS2SMILES", StringComparison.OrdinalIgnoreCase))
                    rawData = (resolvePubChem ? PubChemResolver.ResolveCasToSmiles(innerRaw!) : PubChemResolver.ResolveCasToSmilesOffline(innerRaw!)) ?? innerRaw;
                else if (bridgeFunc.Equals("NAME2SMILES", StringComparison.OrdinalIgnoreCase))
                    rawData = (resolvePubChem ? PubChemResolver.ResolveNameToSmiles(innerRaw!) : PubChemResolver.ResolveNameToSmilesOffline(innerRaw!)) ?? innerRaw;
                else
                    rawData = MoleculeRenderer.TryConvertToSmiles(innerRaw!) ?? innerRaw;
            }
            return true;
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
            if (!resolvePubChem && !ExcelFormulaRewriter.IsSingleCellReference(refAddr))
                return false;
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

        if (!string.IsNullOrWhiteSpace(rawData))
        {
            if (formula.IndexOf("CAS2", StringComparison.OrdinalIgnoreCase) >= 0)
                rawData = (resolvePubChem ? PubChemResolver.ResolveCasToSmiles(rawData) : PubChemResolver.ResolveCasToSmilesOffline(rawData)) ?? rawData;
            else if (formula.IndexOf("NAME2", StringComparison.OrdinalIgnoreCase) >= 0)
                rawData = (resolvePubChem ? PubChemResolver.ResolveNameToSmiles(rawData) : PubChemResolver.ResolveNameToSmilesOffline(rawData)) ?? rawData;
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

        var sb = new StringBuilder(data.Length + (data.Length / maxChunkRawLength) * 4 + 16);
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
        var sb = new StringBuilder(literalExpression.Length);
        foreach (Match m in FormulaStringChunkPattern.Matches(literalExpression))
            sb.Append(m.Groups[1].Value.Replace("\"\"", "\""));
        return sb.ToString();
    }

    private static MSExcel.Range ResolveSingleRefCell(MSExcel.Application app, MSExcel.Worksheet sheet, string refAddr)
    {
        var refCell = refAddr.Contains("!") ? (MSExcel.Range)app.Range[refAddr] : (MSExcel.Range)sheet.Range[refAddr];
        return IsMultiCellRange(refCell) ? (MSExcel.Range)refCell.Cells[1, 1] : refCell;
    }

    internal static bool IsLikelySmiles(string text)
        => MoleculeRenderer.IsLikelySmiles(text);
}
