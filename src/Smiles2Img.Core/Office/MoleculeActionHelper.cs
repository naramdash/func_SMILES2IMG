using System;
using System.Globalization;
using System.Windows.Forms;
using Smiles2Img.Rendering;
using Smiles2Img.Network;
using Smiles2Img.Editors;
using Smiles2Img.UI;

namespace Smiles2Img.Office;

public enum QuickInsertSourceKind
{
    ExplicitStructure = 0,
    ValidatedCas = 1,
    AmbiguousSmiles = 2,
    ChemicalName = 3
}

public sealed class QuickInsertResolution
{
    public string OriginalInput { get; set; } = "";
    public QuickInsertSourceKind SourceKind { get; set; }
    public bool RequiresConfirmation =>
        SourceKind is QuickInsertSourceKind.AmbiguousSmiles or QuickInsertSourceKind.ChemicalName;
    public byte[] PngBytes { get; set; } = Array.Empty<byte>();
    public string? Ket { get; set; }
    public string? Smiles { get; set; }
    public string Formula { get; set; } = "";
    public double MolecularWeight { get; set; }
    public string ResolvedName { get; set; } = "";
}

/// <summary>
/// Shared cross-host command execution helper for Excel, Word, and PowerPoint.
/// Centralizes clipboard copying, format conversion, notifications, and MoleculeInfo dialog display.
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
        var info = MoleculeRenderer.TryGetMoleculeInfo(trimmed, resolvePubChem: false);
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
        return MoleculeRenderer.TryConvertToKet(selectedText)
            ?? MoleculeRenderer.TryConvertToKet(PubChemResolver.ResolveNameToSmiles(selectedText));
    }

    /// <summary>
    /// Validates a CAS Registry Number including its mathematical check digit.
    /// </summary>
    public static bool IsValidCasNumber(string? input) => PubChemResolver.IsValidCasNumber(input);

    /// <summary>
    /// Identifies plain-letter strings that are valid SMILES syntactically yet easily collide
    /// with ordinary English words, initials, or element symbols (e.g. "I", "C", "CO", "NO", "COP", "POP", "COCO").
    /// Explicit prefixes ("SMILES:", "InChI=", "KET:"), punctuation/ring digits, and "CC..." aliphatic chains (e.g. "CCO") are allowed.
    /// </summary>
    public static bool IsAmbiguousPlainAlphaSmiles(string? input)
    {
        if (string.IsNullOrWhiteSpace(input)) return false;
        var trimmed = input!.Trim();

        if (trimmed.StartsWith("SMILES:", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith("KET:", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith("CDXML:", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith("InChI=", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith("1S/", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith("1/", StringComparison.OrdinalIgnoreCase) ||
            trimmed.StartsWith("{", StringComparison.Ordinal) ||
            trimmed.StartsWith("<", StringComparison.Ordinal))
        {
            return false;
        }

        for (int i = 0; i < trimmed.Length; i++)
        {
            char ch = trimmed[i];
            bool isAsciiLetter = (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z');
            if (!isAsciiLetter)
                return false;
        }

        if (trimmed.Length <= 2)
            return true;

        return !trimmed.StartsWith("CC", StringComparison.Ordinal);
    }

    private static bool LooksLikeChemicalNameOrCas(string input)
    {
        if (string.IsNullOrWhiteSpace(input) || input.Length < 2 || input.Length > 160)
            return false;
        if (input.IndexOf('\r') >= 0 || input.IndexOf('\n') >= 0)
            return false;
        if (input.StartsWith("{", StringComparison.Ordinal) ||
            input.StartsWith("<", StringComparison.Ordinal) ||
            input.StartsWith("=", StringComparison.Ordinal) ||
            input.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
            input.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            return false;

        // Reject malformed digit-hyphen-digit triplets that fail the CAS check digit.
        if (PubChemResolver.IsNumericTriplet(input) && !IsValidCasNumber(input))
            return false;

        var tokens = input.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        return tokens.Length is >= 1 and <= 6;
    }

    /// <summary>
    /// Resolves and renders quick-insert input from SMILES, InChI, KET, checksum-validated CAS,
    /// or chemical name, classifying whether user confirmation is required before insertion.
    /// </summary>
    public static bool TryResolveQuickInsertInput(
        string? rawInput,
        RenderOptions? options,
        out QuickInsertResolution? resolution,
        bool resolvePubChem = true)
        => TryResolveQuickInsertInput(rawInput, options, out resolution, out _, resolvePubChem);

    /// <summary>
    /// Resolves and renders quick-insert input, reporting <paramref name="blockedByOffline"/> when
    /// a plausible chemical name or valid CAS number was not in the local offline catalog and
    /// external PubChem lookup is blocked by the active network policy.
    /// </summary>
    public static bool TryResolveQuickInsertInput(
        string? rawInput,
        RenderOptions? options,
        out QuickInsertResolution? resolution,
        out bool blockedByOffline,
        bool resolvePubChem = true)
    {
        resolution = null;
        blockedByOffline = false;
        if (string.IsNullOrWhiteSpace(rawInput))
            return false;

        var trimmed = rawInput!.Trim();
        if (MoleculeRenderer.TryRenderStructure(trimmed, options, out var pngBytes, out var ket, out var smiles) &&
            pngBytes != null)
        {
            var kind = IsAmbiguousPlainAlphaSmiles(trimmed)
                ? QuickInsertSourceKind.AmbiguousSmiles
                : QuickInsertSourceKind.ExplicitStructure;

            var info = MoleculeRenderer.TryGetMoleculeInfo(smiles ?? trimmed, resolvePubChem: false);
            resolution = new QuickInsertResolution
            {
                OriginalInput = trimmed,
                SourceKind = kind,
                PngBytes = pngBytes,
                Ket = ket,
                Smiles = smiles,
                Formula = info?.Formula ?? "",
                MolecularWeight = info?.MolecularWeight ?? 0
            };
            return true;
        }

        var isCas = IsValidCasNumber(trimmed);
        if (!isCas && !LooksLikeChemicalNameOrCas(trimmed))
            return false;

        var resolvedSmiles = PubChemResolver.ResolveNameToSmilesOffline(trimmed);
        if (string.IsNullOrWhiteSpace(resolvedSmiles) && resolvePubChem)
        {
            if (!NetworkPolicyManager.CanUsePubChem)
            {
                blockedByOffline = true;
                return false;
            }
            resolvedSmiles = PubChemResolver.ResolveNameToSmiles(trimmed);
        }

        if (string.IsNullOrWhiteSpace(resolvedSmiles))
            return false;

        if (!MoleculeRenderer.TryRenderStructure(resolvedSmiles, options, out pngBytes, out ket, out smiles) ||
            pngBytes == null)
        {
            return false;
        }

        var molInfo = MoleculeRenderer.TryGetMoleculeInfo(smiles ?? resolvedSmiles, resolvePubChem: false);
        var resolvedName = "";
        if (!isCas)
        {
            try
            {
                resolvedName = PubChemResolver.ResolveCompoundOffline(smiles ?? resolvedSmiles).CompoundName;
            }
            catch { }
        }

        resolution = new QuickInsertResolution
        {
            OriginalInput = trimmed,
            SourceKind = isCas ? QuickInsertSourceKind.ValidatedCas : QuickInsertSourceKind.ChemicalName,
            PngBytes = pngBytes,
            Ket = ket,
            Smiles = smiles,
            Formula = molInfo?.Formula ?? "",
            MolecularWeight = molInfo?.MolecularWeight ?? 0,
            ResolvedName = !string.IsNullOrWhiteSpace(resolvedName) ? resolvedName : trimmed
        };
        return true;
    }

    /// <summary>
    /// Handles an interactive Paste Structure / QuickInsert candidate that was blocked by Offline Mode,
    /// showing an administrator lock notice or offering a 1-click "Enable Online Lookup &amp; Retry" prompt.
    /// Returns true if the user enabled Online Lookup and PubChem resolved a valid structure.
    /// </summary>
    public static bool TryHandleQuickInsertOfflineBlocked(
        string candidate,
        RenderOptions? options,
        IntPtr ownerHwnd,
        out QuickInsertResolution? resolution)
    {
        resolution = null;
        var trimmed = candidate?.Trim() ?? "";
        if (string.IsNullOrEmpty(trimmed)) return false;

        if (NetworkPolicyManager.IsPolicyLocked)
        {
            DialogHelper.ShowInfo(
                $"\"{trimmed}\" is not in the built-in 104-compound offline catalog.\n\n" +
                $"Online PubChem lookup is disabled by {NetworkPolicyManager.PolicyLockReason}.",
                ownerHwnd);
            return false;
        }

        if (NetworkPolicyManager.IsOnlineEnabled && !NetworkPolicyManager.AllowPubChemLookup)
        {
            DialogHelper.ShowInfo(
                $"\"{trimmed}\" is not in the built-in 104-compound offline catalog.\n\n" +
                "PubChem Lookup is disabled in About -> Network & Privacy.",
                ownerHwnd);
            return false;
        }

        var dr = DialogHelper.ConfirmYesNo(
            $"\"{trimmed}\" is not in the built-in offline catalog, and Online Lookup is currently OFF for this file.\n\n" +
            "Click [Yes] to enable Online Lookup for this file and query PubChem now, or [No] to cancel.",
            DialogHelper.ToOwner(ownerHwnd));

        if (dr != DialogResult.Yes)
            return false;

        NetworkPolicyManager.SetOnlineLookupEnabled(true);
        if (TryResolveQuickInsertInput(trimmed, options, out var retryRes, out _, resolvePubChem: true) &&
            retryRes != null && retryRes.PngBytes != null && retryRes.PngBytes.Length > 0)
        {
            resolution = retryRes;
            return true;
        }

        DialogHelper.ShowInfo(
            $"Online Lookup is now enabled for this file, but PubChem could not find a chemical structure for \"{trimmed}\".",
            ownerHwnd);
        return false;
    }

    public static bool ConfirmQuickInsertIfNeeded(QuickInsertResolution? resolution, IntPtr ownerHwnd)
    {
        if (resolution == null) return false;
        if (!resolution.RequiresConfirmation) return true;

        var mwText = resolution.MolecularWeight > 0
            ? $" (MW {resolution.MolecularWeight.ToString("F2", CultureInfo.InvariantCulture)} g/mol)"
            : "";
        var formulaLine = !string.IsNullOrWhiteSpace(resolution.Formula)
            ? $"• Formula: {resolution.Formula}{mwText}\n"
            : "";
        var smilesLine = !string.IsNullOrWhiteSpace(resolution.Smiles)
            ? $"• SMILES: {resolution.Smiles}\n"
            : "";

        string message;
        if (resolution.SourceKind == QuickInsertSourceKind.AmbiguousSmiles)
        {
            message =
                $"Text \"{resolution.OriginalInput}\" could be an ordinary word or abbreviation, or a SMILES string:\n\n" +
                formulaLine +
                smilesLine +
                "\nInsert this molecular structure?\n(Tip: prefix with \"SMILES:\" to skip confirmation.)";
        }
        else
        {
            var nameLine = !string.IsNullOrWhiteSpace(resolution.ResolvedName)
                ? $"• Matched Name: {resolution.ResolvedName}\n"
                : "";
            message =
                $"Interpreted \"{resolution.OriginalInput}\" as a chemical compound name:\n\n" +
                nameLine +
                formulaLine +
                smilesLine +
                "\nInsert this molecular structure?";
        }

        return DialogHelper.ConfirmYesNo(message, DialogHelper.ToOwner(ownerHwnd)) == DialogResult.Yes;
    }

    /// <summary>
    /// Renders quick-insert input from SMILES, InChI, KET, or chemical name/CAS (with offline dictionary + optional PubChem lookup).
    /// </summary>
    public static bool TryRenderQuickInsertInput(
        string? rawInput,
        RenderOptions? options,
        out byte[]? pngBytes,
        out string? ket,
        out string? smiles,
        bool resolvePubChem = true)
    {
        if (TryResolveQuickInsertInput(rawInput, options, out var res, resolvePubChem) && res != null)
        {
            pngBytes = res.PngBytes;
            ket = res.Ket;
            smiles = res.Smiles;
            return true;
        }
        pngBytes = null;
        ket = null;
        smiles = null;
        return false;
    }

    public static MoleculeInfo? TryResolveMolstarInfo(string? altText, string? title, bool resolvePubChem)
    {
        if (!StructureMetadata.IsMolstar(altText, title))
            return null;

        var meta = MolstarSessionManager.ParseAltText(altText, title);
        if (meta == null || string.IsNullOrWhiteSpace(meta.Pdb))
            return null;

        (string Title, double? WeightKDa) pdbInfo = resolvePubChem
            ? PubChemResolver.ResolvePdb(meta.Pdb)
            : PubChemResolver.ResolvePdbOffline(meta.Pdb);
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
            var inchi = MoleculeRenderer.TryConvertToInchi(targetData);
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
            var ket = alreadyKet ? rawStructureOrKet : MoleculeRenderer.TryConvertToKet(rawStructureOrKet);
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
            var cdxml = MoleculeRenderer.TryConvertToCdxml(targetData);
            if (string.IsNullOrEmpty(cdxml))
            {
                MoleculeNotification.NotifyWarning("ChemDraw XML (CDXML)", emptyWarning);
                return;
            }
            SafeClipboard.SetText(cdxml!);
            MoleculeNotification.NotifyCopied("ChemDraw XML (CDXML)", $"ChemDraw CDXML copied ({cdxml!.Length:N0} chars)");
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning("ChemDraw XML (CDXML)", "Error generating CDXML: " + ex.Message);
        }
    }

    public static void CopySvg(string? targetData, string emptyWarning, string title = "SVG Vector", string successMessage = "Vector graphic copied to clipboard")
    {
        try
        {
            var svg = MoleculeRenderer.RenderSvg(targetData, RenderOptions.Default);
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
            string mw = info.MolecularWeight.ToString("F2", System.Globalization.CultureInfo.InvariantCulture);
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
            // resolve only local Indigo descriptors + built-in catalog + local disk cache (<100ms).
            // Users can explicitly opt in via the [Lookup Name on PubChem] button inside the dialog.
            var info = getInfo(false);
            if (info == null)
            {
                DialogHelper.ShowInfo(emptyMessage, ownerHwnd);
                return;
            }

            info = MoleculeRenderer.AttachLocalCompoundName(info);
            MoleculeInfoDialog.ShowModal(info, "Molecule Info & Chemical Properties", DialogHelper.ToOwner(ownerHwnd));
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while calculating molecule info:\n" + ex.Message, ownerHwnd);
        }
    }
}
