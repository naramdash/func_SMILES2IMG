using System;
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
            // Never auto-transmit SMILES to PubChem when opening Molecule Info;
            // resolve only local RDKit descriptors + built-in catalog + local disk cache (<100ms).
            // Users can explicitly opt in via the [Lookup Name on PubChem] button inside the dialog.
            var info = getInfo(false);
            if (info == null)
            {
                DialogHelper.ShowInfo(emptyMessage, ownerHwnd);
                return;
            }

            info = CompoundInfoResolver.AttachLocalCompoundName(info);
            MoleculeInfoDialog.ShowModal(info, "Molecule Info & Chemical Properties", DialogHelper.ToOwner(ownerHwnd));
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while calculating molecule info:\n" + ex.Message, ownerHwnd);
        }
    }
}
