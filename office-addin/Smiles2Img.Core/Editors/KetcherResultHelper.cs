using System;
using System.Windows.Forms;
using Smiles2Img.Network;
using Smiles2Img.Office;
using Smiles2Img.Rendering;
using Smiles2Img.UI;

namespace Smiles2Img.Editors;

public readonly struct KetcherDialogOutcome
{
    public string? Ket { get; }
    public string Smiles { get; }
    public byte[] PngBytes { get; }
    public string? EffectiveStyle { get; }

    public KetcherDialogOutcome(string? ket, string smiles, byte[] pngBytes, string? effectiveStyle)
    {
        Ket = ket;
        Smiles = smiles;
        PngBytes = pngBytes;
        EffectiveStyle = effectiveStyle;
    }
}

/// <summary>
/// Bridges <see cref="KetcherForm"/> editor results with 2D PNG rendering, preserved STYLE:/HL:
/// re-rendering on double-click re-edits, and offline structure preloading from selected text.
/// </summary>
public static class KetcherResultHelper
{
    /// <summary>
    /// Opens the pooled Ketcher 2D editor for inserting a new structure (optionally preloaded from selected text),
    /// compacting KET JSON and honoring bg=white consistently across Excel, Word, and PowerPoint.
    /// </summary>
    public static bool TryShowInsertDialog(
        string hostContext,
        string? selectedText,
        IntPtr ownerHwnd,
        out KetcherDialogOutcome outcome)
    {
        outcome = default;
        var initialStructure = ExtractPreloadForKetcher(selectedText);
        using var form = KetcherForm.Rent(hostContext, initialStructure);
        var result = DialogHelper.ShowModalDialog(form, ownerHwnd);
        if (result != DialogResult.OK || (string.IsNullOrWhiteSpace(form.ResultKet) && string.IsNullOrWhiteSpace(form.ResultSmiles)))
            return false;

        var rawKet = form.ResultKet?.Trim();
        var smiles = form.ResultSmiles?.Trim() ?? "";
        if (string.IsNullOrWhiteSpace(smiles) && !MoleculeRenderer.HasRenderableKetContent(rawKet))
            return false;

        var ket = !string.IsNullOrWhiteSpace(rawKet) ? StructureConverter.CompactKet(rawKet) : null;
        var pngBytes = ResolvePngBytes(form, ket, smiles);
        if (pngBytes == null || pngBytes.Length == 0)
            return false;

        var effectiveStyle = MergeResultBackgroundIntoStyle(null, null, form.ResultBackground);
        outcome = new KetcherDialogOutcome(ket, smiles, pngBytes, effectiveStyle);
        return true;
    }

    /// <summary>
    /// Opens the pooled Ketcher 2D editor for editing an existing structure in place,
    /// preserving any STYLE:/HL: metadata while applying bg=white when toggled in Ketcher.
    /// </summary>
    public static bool TryShowEditDialog(
        string hostContext,
        string existingStructure,
        string? existingStyle,
        string? existingHighlight,
        IntPtr ownerHwnd,
        out KetcherDialogOutcome outcome)
    {
        outcome = default;
        using var form = KetcherForm.Rent(hostContext, existingStructure, existingStyle);
        var result = DialogHelper.ShowModalDialog(form, ownerHwnd);
        if (result != DialogResult.OK || (string.IsNullOrWhiteSpace(form.ResultKet) && string.IsNullOrWhiteSpace(form.ResultSmiles)))
            return false;

        var rawKet = form.ResultKet;
        var ket = !string.IsNullOrWhiteSpace(rawKet) ? StructureConverter.CompactKet(rawKet) : null;
        var smiles = form.ResultSmiles?.Trim() ?? "";
        var pngBytes = ResolvePngBytesWithPreservedStyle(form, ket, smiles, existingStyle, existingHighlight, out var effectiveStyle);
        if (pngBytes == null || pngBytes.Length == 0)
            return false;

        outcome = new KetcherDialogOutcome(ket, smiles, pngBytes, effectiveStyle);
        return true;
    }

    public static byte[]? ResolvePngBytes(KetcherForm form, string? ket, string? smiles)
    {
        var pngBytes = form.ResultPngBytes;
        if (pngBytes != null && pngBytes.Length > 0) return pngBytes;

        var opts = new RenderOptions { Background = form.ResultBackground };

        if (!string.IsNullOrWhiteSpace(ket))
        {
            try
            {
                pngBytes = MoleculeRenderer.RenderKet(ket!, opts);
                if (pngBytes != null && pngBytes.Length > 0) return pngBytes;
            }
            catch { }
        }

        if (!string.IsNullOrWhiteSpace(smiles))
        {
            try
            {
                pngBytes = MoleculeRenderer.Render(smiles!, opts);
                if (pngBytes != null && pngBytes.Length > 0) return pngBytes;
            }
            catch { }
        }

        return null;
    }

    internal static string? MergeResultBackgroundIntoStyle(string? existingStyle, string? existingHighlight, string? resultBackground)
    {
        var effectiveStyle = string.IsNullOrWhiteSpace(existingStyle) ? null : existingStyle!.Trim();
        if (!string.Equals(resultBackground, "white", StringComparison.OrdinalIgnoreCase))
            return effectiveStyle;

        if (effectiveStyle == null && string.IsNullOrWhiteSpace(existingHighlight))
            return "bg=white";

        if (RenderOptions.TryParse(effectiveStyle, existingHighlight, out var bgCheck, out _))
        {
            bgCheck.Background = "white";
            var minimal = bgCheck.ToMinimalStyleString();
            return string.IsNullOrWhiteSpace(minimal) ? null : minimal;
        }

        return effectiveStyle;
    }

    /// <summary>
    /// Resolves PNG bytes after a Ketcher edit while preserving previously applied STYLE:/HL: metadata.
    /// When neither style nor highlight was applied, preserves form.ResultPngBytes verbatim (zero regression)
    /// while recording "bg=white" if the user toggled white background in Ketcher.
    /// </summary>
    public static byte[]? ResolvePngBytesWithPreservedStyle(
        KetcherForm form,
        string? ket,
        string? smiles,
        string? existingStyle,
        string? existingHighlight,
        out string? effectiveStyle)
    {
        var trimmedStyle = string.IsNullOrWhiteSpace(existingStyle) ? null : existingStyle!.Trim();
        var trimmedHl = string.IsNullOrWhiteSpace(existingHighlight) ? null : existingHighlight!.Trim();
        effectiveStyle = MergeResultBackgroundIntoStyle(trimmedStyle, trimmedHl, form.ResultBackground);

        if (trimmedStyle == null && trimmedHl == null)
            return ResolvePngBytes(form, ket, smiles);

        if (RenderOptions.TryParse(effectiveStyle, trimmedHl, out var opts, out _))
        {
            var source = !string.IsNullOrWhiteSpace(ket) ? ket : smiles;
            if (!string.IsNullOrWhiteSpace(source) &&
                MoleculeRenderer.TryRenderStructure(source, opts, out var styledPng, out _, out _) &&
                styledPng != null && styledPng.Length > 0)
            {
                return styledPng;
            }
        }

        return ResolvePngBytes(form, ket, smiles);
    }

    /// <summary>
    /// Extracts an offline-validated SMILES or KET structure (or built-in/cached chemical name)
    /// from selected document text to preload into the Ketcher 2D editor without network latency.
    /// </summary>
    public static string ExtractPreloadForKetcher(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return "";
        var trimmed = text!.Trim();

        if (!PasteStructureWorkflow.IsAmbiguousPlainAlphaSmiles(trimmed) &&
            StructureConverter.TryResolveStructurePayload(trimmed, out var ket, out var smiles))
        {
            if (!string.IsNullOrWhiteSpace(ket)) return ket!;
            if (!string.IsNullOrWhiteSpace(smiles)) return smiles!;
        }

        return PubChemResolver.ResolveNameToSmilesOffline(trimmed) ?? "";
    }

    /// <summary>
    /// Prepares a structure payload for loading into the Ketcher 2D canvas.
    /// Preserves existing KET 2D geometry verbatim, while converting plain SMILES / InChI /
    /// reaction SMILES / CDXML into Indigo's dearomatized horizontal-layout KET so the Ketcher
    /// canvas matches the exact Kekule bonds and orientation shown by Excel in-cell formulas.
    /// </summary>
    public static string PrepareInitialStructureForCanvas(string? structure)
    {
        if (string.IsNullOrWhiteSpace(structure)) return "";
        var trimmed = structure!.Trim();

        if (MoleculeRenderer.IsKet(trimmed))
            return MoleculeRenderer.CleanKet(trimmed);

        var ket = StructureConverter.TryConvertToKet(trimmed);
        return !string.IsNullOrWhiteSpace(ket) ? ket! : trimmed;
    }
}
