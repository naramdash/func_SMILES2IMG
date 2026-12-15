using Smiles2Img.Network;
using Smiles2Img.Office;
using Smiles2Img.Rendering;
using MSWord = Microsoft.Office.Interop.Word;

namespace Smiles2Img.Word;

public static partial class WordStructureManager
{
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
        var targetData = MoleculeActionHelper.ResolveStructureOrText(
            ExtractSmiles(title, altText), ExtractStructure(altText, title), selectedText);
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

    public static void CopySelectedMoleculeSvg(MSWord.Application app)
    {
        var (targetData, style, highlight) = GetGraphicSelection(app, resolvePubChem: true);
        MoleculeActionHelper.CopySvgWithStyle(
            targetData, style, highlight,
            "Could not render SVG from the selected structure or text.");
    }

    public static void CopySelectedMoleculePng(MSWord.Application app)
    {
        var (targetData, style, highlight) = GetGraphicSelection(app, resolvePubChem: false);
        MoleculeActionHelper.CopyPngImage(targetData, style, highlight, "Could not render PNG from the selected structure or text.");
    }

    private static (string? Structure, string? Style, string? Highlight) GetGraphicSelection(MSWord.Application app, bool resolvePubChem)
    {
        GetSelectionTexts(app, out var altText, out var title, out var selectedText);
        var targetData = MoleculeActionHelper.ResolveStructureOrText(
            ExtractStructure(altText, title), ExtractSmiles(title, altText), selectedText, resolvePubChem);
        return (targetData, StructureMetadata.ExtractStyle(title, altText), StructureMetadata.ExtractHighlight(title, altText));
    }

    public static void CopySelectedMoleculeCas(MSWord.Application app) =>
        MoleculeActionHelper.CopyCasNumber(resolvePubChem => GetSelectedMoleculeInfo(app, resolvePubChem));

    public static void CopySelectedMoleculeInfo(MSWord.Application app) => ShowSelectedMoleculeInfo(app);

    public static MoleculeInfo? GetSelectedMoleculeInfo(MSWord.Application app, bool resolvePubChem = false)
    {
        GetSelectionTexts(app, out var altText, out var title, out var selectedText);
        if (altText != null || title != null)
        {
            var molstarInfo = MoleculeActionHelper.TryResolveMolstarInfo(altText, title, resolvePubChem);
            if (molstarInfo != null) return molstarInfo;
        }

        var targetData = MoleculeActionHelper.ResolveStructureOrText(
            ExtractSmiles(title, altText), ExtractStructure(altText, title), selectedText, resolvePubChem);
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
}
