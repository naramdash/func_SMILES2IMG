using System;
using System.Drawing;
using System.Globalization;
using Smiles2Img.Editors;
using Smiles2Img.Network;
using Smiles2Img.Rendering;
using Smiles2Img.UI;

namespace Smiles2Img.Office;

/// <summary>
/// Shared cross-host clipboard copy, format export, Mol* metadata lookup, and MoleculeInfo dialog actions
/// reused across Excel, Word, and PowerPoint. Paste Structure classification &amp; candidate resolution live
/// in <see cref="PasteStructureWorkflow"/>.
/// </summary>
public static class MoleculeActionHelper
{
    public static string? ResolveSmilesWithTextFallback(string? extractedSmiles, string? selectedText, bool resolvePubChem = true)
    {
        if (!string.IsNullOrWhiteSpace(extractedSmiles))
            return extractedSmiles;
        if (string.IsNullOrWhiteSpace(selectedText))
            return null;

        var trimmed = selectedText!.Trim();
        var info = MoleculePropertyCalculator.TryGetMoleculeInfo(trimmed);
        if (info != null && !string.IsNullOrWhiteSpace(info.Smiles))
            return info.Smiles;

        if (MoleculeRenderer.TryRenderStructure(trimmed, RenderOptions.Default, out _, out _, out var renderedSmiles) &&
            !string.IsNullOrWhiteSpace(renderedSmiles))
        {
            return renderedSmiles;
        }

        return resolvePubChem
            ? PubChemResolver.ResolveNameToSmiles(trimmed)
            : PubChemResolver.ResolveNameToSmilesOffline(trimmed);
    }

    /// <summary>
    /// Resolves usable structure/SMILES data from extracted metadata first, falling back to
    /// offline structure parsing or chemical name lookup on selected document text.
    /// </summary>
    public static string? ResolveStructureOrText(
        string? extractedPrimary,
        string? extractedSecondary,
        string? selectedText,
        bool resolvePubChem = true)
    {
        if (!string.IsNullOrWhiteSpace(extractedPrimary))
            return extractedPrimary;
        if (!string.IsNullOrWhiteSpace(extractedSecondary))
            return extractedSecondary;
        return ResolveSmilesWithTextFallback(null, selectedText, resolvePubChem);
    }

    public static string? ResolveKetWithTextFallback(string? extractedStructure, string? selectedText)
    {
        if (!string.IsNullOrWhiteSpace(extractedStructure) || string.IsNullOrWhiteSpace(selectedText))
            return extractedStructure;
        return StructureConverter.TryConvertToKet(selectedText)
            ?? StructureConverter.TryConvertToKet(PubChemResolver.ResolveNameToSmiles(selectedText));
    }

    public static MoleculeInfo? TryResolveMolstarInfo(string? altText, string? title, bool resolvePubChem)
    {
        if (!StructureMetadata.IsMolstar(altText, title))
            return null;

        var meta = MolstarSessionManager.ParseAltText(altText, title);
        if (meta == null || string.IsNullOrWhiteSpace(meta.Pdb))
            return null;

        (string Title, double? WeightKDa) pdbInfo = resolvePubChem
            ? RcsbPdbClient.ResolvePdb(meta.Pdb)
            : RcsbPdbClient.ResolvePdbOffline(meta.Pdb);
        return new MoleculeInfo
        {
            CompoundName = !string.IsNullOrEmpty(pdbInfo.Title) ? pdbInfo.Title : $"PDB {meta.Pdb}",
            IupacName = $"PDB Entry: {meta.Pdb}",
            Formula = "Macromolecular Complex",
            MolecularWeight = pdbInfo.WeightKDa.HasValue ? pdbInfo.WeightKDa.Value * 1000.0 : 0.0,
            ExactMass = 0,
            Smiles = $"PDB:{meta.Pdb}",
            IsReaction = false,
            IsMacromolecule = true
        };
    }

    public static void CopySmiles(string? smiles, string emptyWarning)
    {
        try
        {
            if (string.IsNullOrEmpty(smiles))
            {
                MoleculeNotification.NotifyWarning("SMILES", emptyWarning);
                return;
            }
            SafeClipboard.SetText(smiles!);
            MoleculeNotification.NotifyCopied("SMILES", smiles!);
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning("SMILES", "Error extracting SMILES: " + ex.Message);
        }
    }

    public static void CopyInchi(string? targetData, string emptyWarning)
    {
        try
        {
            var inchi = StructureConverter.TryConvertToInchi(targetData);
            if (string.IsNullOrEmpty(inchi))
            {
                MoleculeNotification.NotifyWarning("InChI", emptyWarning);
                return;
            }
            SafeClipboard.SetText(inchi!);
            MoleculeNotification.NotifyCopied("InChI", inchi!);
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning("InChI", "Error generating InChI: " + ex.Message);
        }
    }

    public static void CopyKet(string? rawStructureOrKet, string emptyWarning, bool alreadyKet = false)
    {
        try
        {
            var ket = alreadyKet ? rawStructureOrKet : StructureConverter.TryConvertToKet(rawStructureOrKet);
            if (string.IsNullOrEmpty(ket))
            {
                MoleculeNotification.NotifyWarning("Canvas Data (KET)", emptyWarning);
                return;
            }
            SafeClipboard.SetText(ket!);
            MoleculeNotification.NotifyCopied("Canvas Data (KET)", ket!);
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning("Canvas Data (KET)", "Error copying canvas data: " + ex.Message);
        }
    }

    public static void CopyCdxml(string? targetData, string emptyWarning)
    {
        try
        {
            if (!StructureConverter.TryConvertToChemDrawPayloads(targetData, out var cdxBytes, out var cdxml, out var mdlctBytes) ||
                (cdxBytes == null && string.IsNullOrEmpty(cdxml)))
            {
                MoleculeNotification.NotifyWarning("ChemDraw (CDX / CDXML)", emptyWarning);
                return;
            }

            if (!SafeClipboard.SetChemDrawFormats(cdxBytes, cdxml, mdlctBytes))
            {
                MoleculeNotification.NotifyWarning("ChemDraw (CDX / CDXML)", "Could not write ChemDraw structure to the clipboard.");
                return;
            }

            if (cdxBytes != null)
            {
                MoleculeNotification.NotifyCopied(
                    "ChemDraw (CDX / CDXML)",
                    $"Ready for Ctrl+V in ChemDraw (CDX {cdxBytes.Length:N0} B + CDXML)");
            }
            else
            {
                MoleculeNotification.NotifyCopied(
                    "ChemDraw XML (CDXML)",
                    $"ChemDraw CDXML copied ({cdxml!.Length:N0} chars)");
            }
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning("ChemDraw (CDX / CDXML)", "Error generating ChemDraw payload: " + ex.Message);
        }
    }

    public static void CopySvgWithStyle(
        string? targetData,
        string? style,
        string? highlight,
        string emptyWarning,
        string title = "Vector SVG",
        string successMessage = "Scalable SVG copied to clipboard")
    {
        RenderOptions? opts = null;
        if ((!string.IsNullOrWhiteSpace(style) || !string.IsNullOrWhiteSpace(highlight)) &&
            RenderOptions.TryParse(style, highlight, out var parsed, out _))
        {
            opts = parsed;
        }
        CopySvg(targetData, emptyWarning, title: title, successMessage: successMessage, options: opts);
    }

    public static void CopySvg(
        string? targetData,
        string emptyWarning,
        string title = "SVG Vector",
        string successMessage = "Vector graphic copied to clipboard",
        RenderOptions? options = null)
    {
        try
        {
            var svg = MoleculeRenderer.RenderSvg(targetData, options ?? RenderOptions.Default);
            if (string.IsNullOrEmpty(svg) || !SvgClipboardHelper.CopySvgToClipboard(svg))
            {
                MoleculeNotification.NotifyWarning(title, emptyWarning);
                return;
            }
            MoleculeNotification.NotifyCopied(title, successMessage);
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning(title, "Error copying SVG: " + ex.Message);
        }
    }

    public static void CopySubstanceName(Func<bool, MoleculeInfo?> getInfo, string emptyWarning)
    {
        try
        {
            var info = getInfo(true);
            if (info == null || string.IsNullOrWhiteSpace(info.CompoundName))
            {
                string msg = (info != null && !NetworkPolicyManager.CanUsePubChem)
                    ? NetworkPolicyManager.GetPubChemBlockedMessage("Name not in local catalog")
                    : emptyWarning;
                MoleculeNotification.NotifyWarning("Substance Name", msg);
                return;
            }
            SafeClipboard.SetText(info.CompoundName);
            MoleculeNotification.NotifyCopied("Substance Name", info.CompoundName);
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning("Substance Name", "Error copying substance name: " + ex.Message);
        }
    }

    internal static (string? Cas, string? Warning) ResolveCasForCopy(MoleculeInfo? info, string? documentKey)
    {
        if (info == null)
            return (null, "Select a molecular structure or chemical text first.");
        if (!info.CanHaveCasNumber)
            return (null, "CAS lookup requires a small molecule without query atoms or R-groups.");

        string? cas = string.IsNullOrWhiteSpace(info.CasNumber)
            ? PubChemResolver.ResolveSmilesToCasOffline(info.Smiles)
            : info.CasNumber;
        if (!string.IsNullOrWhiteSpace(cas))
            return (cas, null);
        if (!NetworkPolicyManager.CanUsePubChemForDocument(documentKey))
            return (null, NetworkPolicyManager.GetPubChemBlockedMessage("CAS not in local catalog", documentKey));

        cas = PubChemResolver.ResolveSmilesToCas(info.Smiles, documentKey: documentKey);
        return !string.IsNullOrWhiteSpace(cas)
            ? (cas, null)
            : (null, "No CAS Registry Number found for the selected structure.");
    }

    public static void CopyCasNumber(Func<bool, MoleculeInfo?> getInfo)
    {
        const string title = "CAS Number";
        try
        {
            var documentKey = NetworkPolicyManager.ActiveDocumentKey;
            var (cas, warning) = ResolveCasForCopy(getInfo(false), documentKey);
            if (cas == null || !SafeClipboard.SetText(cas))
            {
                MoleculeNotification.NotifyWarning(title, warning ?? "Could not write the CAS Number to the clipboard.");
                return;
            }
            MoleculeNotification.NotifyCopied(title, cas);
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning(title, "Error copying CAS Number: " + ex.Message);
        }
    }

    internal static bool TryCopyPngImage(string? targetData, string? style = null, string? highlight = null)
    {
        var options = RenderOptions.TryParse(style, highlight, out var parsed, out _) ? parsed : RenderOptions.Default;
        options.Background = "transparent";
        var fallback = options.Theme is ColorTheme.Dark or ColorTheme.DarkMono
            ? Color.FromArgb(0x1E, 0x29, 0x3B)
            : Color.White;
        return MoleculeRenderer.TryRenderStructure(targetData, options, out var png, out _, out _) &&
            SafeClipboard.SetPngImage(png, fallback);
    }

    public static void CopyPngImage(string? targetData, string? style, string? highlight, string emptyWarning)
    {
        const string title = "PNG Image";
        try
        {
            if (TryCopyPngImage(targetData, style, highlight))
                MoleculeNotification.NotifyCopied(title, "Transparent PNG copied to clipboard");
            else
                MoleculeNotification.NotifyWarning(title, emptyWarning);
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning(title, "Error copying PNG: " + ex.Message);
        }
    }

    public static void CopyFormula(Func<bool, MoleculeInfo?> getInfo, string emptyWarning, string copiedTitle = "Chemical Formula")
    {
        try
        {
            var info = getInfo(false);
            if (info == null || string.IsNullOrWhiteSpace(info.Formula))
            {
                MoleculeNotification.NotifyWarning("Formula", emptyWarning);
                return;
            }
            SafeClipboard.SetText(info.Formula);
            MoleculeNotification.NotifyCopied(copiedTitle, info.Formula);
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning("Formula", "Error copying formula: " + ex.Message);
        }
    }

    public static void CopyMolecularWeight(Func<bool, MoleculeInfo?> getInfo, string emptyWarning)
    {
        try
        {
            var info = getInfo(false);
            if (info == null || info.MolecularWeight <= 0)
            {
                MoleculeNotification.NotifyWarning("Molecular Weight", emptyWarning);
                return;
            }
            string mw = info.MolecularWeight.ToString("F2", CultureInfo.InvariantCulture);
            SafeClipboard.SetText(mw);
            MoleculeNotification.NotifyCopied("Molecular Weight", $"{mw} g/mol");
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning("Molecular Weight", "Error copying molecular weight: " + ex.Message);
        }
    }

    public static void CopyInchiKey(Func<bool, MoleculeInfo?> getInfo, string emptyWarning)
    {
        try
        {
            var info = getInfo(false);
            if (info == null || string.IsNullOrWhiteSpace(info.InChIKey))
            {
                MoleculeNotification.NotifyWarning("InChIKey", emptyWarning);
                return;
            }
            SafeClipboard.SetText(info.InChIKey);
            MoleculeNotification.NotifyCopied("InChIKey", info.InChIKey);
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning("InChIKey", "Error copying InChIKey: " + ex.Message);
        }
    }

    public static void CopySummary(
        Func<bool, MoleculeInfo?> getInfo,
        MoleculeSummaryFormat format,
        string copiedTitle,
        string fallbackDetail,
        string emptyWarning,
        string errorActionDescription)
    {
        try
        {
            var info = getInfo(true);
            if (info == null)
            {
                MoleculeNotification.NotifyWarning("Molecule Info", emptyWarning);
                return;
            }
            string text = info.FormatClipboardSummary(format);
            string? html = info.FormatHtmlForSummary(format);
            SafeClipboard.SetTextAndHtml(text, html);
            var detail = info.SubstanceName ?? info.Formula ?? fallbackDetail;
            if (string.IsNullOrWhiteSpace(info.CompoundName) &&
                !info.IsReaction && !info.HasQueryOrDummyAtoms && !info.IsMacromolecule &&
                !NetworkPolicyManager.CanUsePubChem)
            {
                detail += " (local properties; Online Lookup OFF)";
            }
            MoleculeNotification.NotifyCopied(copiedTitle, detail);
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning("Molecule Info", $"Error copying {errorActionDescription}: " + ex.Message);
        }
    }

    public static void ShowMoleculeInfoDialog(Func<bool, MoleculeInfo?> getInfo, IntPtr ownerHwnd, string emptyMessage)
    {
        try
        {
            // Opening the dialog uses local descriptors and identifiers.
            // The dialog requests missing PubChem identifiers only on explicit lookup.
            var info = getInfo(false);
            if (info == null)
            {
                DialogHelper.ShowInfo(emptyMessage, ownerHwnd);
                return;
            }

            MoleculeInfoDialog.ShowModal(info, "Molecule Info & Chemical Properties", DialogHelper.ToOwner(ownerHwnd));
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while calculating molecule info:\n" + ex.Message, ownerHwnd);
        }
    }
}
