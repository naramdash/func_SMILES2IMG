using Smiles2Img.Network;
using Smiles2Img.Office;
using Smiles2Img.Rendering;
using Smiles2Img.UI;
using MsoTriState = Microsoft.Office.Core.MsoTriState;
using MSPowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace Smiles2Img.PowerPoint;

public static partial class PowerPointStructureManager
{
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

    private static string? ResolveTargetData(MSPowerPoint.Shape? shape, string? selectedText, bool structureFirst = false, bool resolvePubChem = true)
    {
        var extractedPrimary = shape == null
            ? null
            : (structureFirst ? ExtractStructure(shape) : ExtractSmiles(shape));
        var extractedSecondary = shape == null
            ? null
            : (structureFirst ? ExtractSmiles(shape) : ExtractStructure(shape));
        return MoleculeActionHelper.ResolveStructureOrText(extractedPrimary, extractedSecondary, selectedText, resolvePubChem);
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
        var (targetData, style, highlight) = GetGraphicSelection(app, resolvePubChem: true);
        if (string.IsNullOrEmpty(targetData))
        {
            MoleculeNotification.NotifyWarning("SVG Vector", "Please select a molecular structure picture or text first.");
            return;
        }
        MoleculeActionHelper.CopySvgWithStyle(
            targetData, style, highlight,
            "Could not generate SVG vector image from the selected structure.",
            title: "SVG Vector",
            successMessage: "Vector graphic copied to clipboard");
    }

    public static void CopySelectedMoleculePng(MSPowerPoint.Application app)
    {
        var (targetData, style, highlight) = GetGraphicSelection(app, resolvePubChem: false);
        MoleculeActionHelper.CopyPngImage(targetData, style, highlight, "Could not render PNG from the selected structure or text.");
    }

    private static (string? Structure, string? Style, string? Highlight) GetGraphicSelection(MSPowerPoint.Application app, bool resolvePubChem)
    {
        GetSelectedShapeOrText(app, out var shape, out var selectedText);
        var targetData = ResolveTargetData(shape, selectedText, structureFirst: true, resolvePubChem: resolvePubChem);
        if (shape == null || string.IsNullOrEmpty(targetData))
            return (targetData, null, null);
        var meta = ReadShapeMetadata(shape);
        return (targetData, meta.ResolveStyle(), meta.ResolveHighlight());
    }

    public static void CopySelectedMoleculeCas(MSPowerPoint.Application app) =>
        MoleculeActionHelper.CopyCasNumber(resolvePubChem => GetSelectedMoleculeInfo(app, resolvePubChem));

    public static void CopySelectedMoleculeInfo(MSPowerPoint.Application app) => ShowSelectedMoleculeInfo(app);

    public static MoleculeInfo? GetSelectedMoleculeInfo(MSPowerPoint.Application app, bool resolvePubChem = false)
    {
        GetSelectedShapeOrText(app, out var shape, out var selectedText);
        if (shape != null)
        {
            var molstarInfo = MoleculeActionHelper.TryResolveMolstarInfo(shape.AlternativeText, shape.Title, resolvePubChem);
            if (molstarInfo != null) return molstarInfo;
        }

        var targetData = ResolveTargetData(shape, selectedText, structureFirst: false, resolvePubChem: resolvePubChem);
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
}
