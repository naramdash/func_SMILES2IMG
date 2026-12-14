using System;
using System.Collections.Generic;
using System.Globalization;
using System.Windows.Forms;
using Smiles2Img.Network;
using Smiles2Img.Rendering;
using Smiles2Img.UI;

namespace Smiles2Img.Office;

public enum PasteStructureSourceKind
{
    ExplicitStructure = 0,
    ValidatedCas = 1,
    AmbiguousSmiles = 2,
    ChemicalName = 3
}

public enum PasteStructureOutcome
{
    NotFound = 0,
    Resolved = 1,
    HandledOrCancelled = 2
}

/// <summary>
/// Tag-less candidate for hosts that only need the resolved structure (e.g. Excel cell formula paste).
/// </summary>
public readonly struct PasteStructureCandidate
{
    public string? Text { get; }
    public Func<string?>? TextProvider { get; }

    public PasteStructureCandidate(string? text)
    {
        Text = text;
        TextProvider = null;
    }

    public PasteStructureCandidate(Func<string?> textProvider)
    {
        Text = null;
        TextProvider = textProvider;
    }

    internal string? ResolveRawText() => Text ?? TextProvider?.Invoke();
}

/// <summary>
/// Tagged candidate carrying host-specific placement metadata (e.g., clear Word text selection,
/// replace PowerPoint TextBox bounds) without forcing host-specific flags into shared core logic.
/// </summary>
public readonly struct PasteStructureCandidate<TTag>
{
    public string? Text { get; }
    public Func<string?>? TextProvider { get; }
    public TTag Tag { get; }

    public PasteStructureCandidate(string? text, TTag tag)
    {
        Text = text;
        TextProvider = null;
        Tag = tag;
    }

    public PasteStructureCandidate(Func<string?> textProvider, TTag tag)
    {
        Text = null;
        TextProvider = textProvider;
        Tag = tag;
    }

    internal string? ResolveRawText() => Text ?? TextProvider?.Invoke();
}

public sealed class PasteStructureResolution
{
    public string OriginalInput { get; set; } = "";
    public PasteStructureSourceKind SourceKind { get; set; }
    public bool RequiresConfirmation =>
        SourceKind is PasteStructureSourceKind.AmbiguousSmiles or PasteStructureSourceKind.ChemicalName;
    public byte[] PngBytes { get; set; } = Array.Empty<byte>();
    public string? Ket { get; set; }
    public string? Smiles { get; set; }
    public string Formula { get; set; } = "";
    public double MolecularWeight { get; set; }
    public string ResolvedName { get; set; } = "";
}

/// <summary>
/// Dedicated Paste Structure input classifier, lazy candidate resolution state machine,
/// ambiguous-name confirmation UI, and offline-mode opt-in retry workflow shared across Excel, Word, and PowerPoint.
/// </summary>
public static class PasteStructureWorkflow
{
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
            trimmed.StartsWith("CDX:", StringComparison.OrdinalIgnoreCase) ||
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
            input.StartsWith("CDX:", StringComparison.OrdinalIgnoreCase) ||
            input.StartsWith("CDXML:", StringComparison.OrdinalIgnoreCase) ||
            input.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
            input.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            return false;

        // Reject malformed digit-hyphen-digit triplets that fail the CAS check digit.
        if (OfflineCompoundCatalog.IsNumericTriplet(input) && !OfflineCompoundCatalog.IsValidCasNumber(input))
            return false;

        var tokens = input.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries);
        return tokens.Length is >= 1 and <= 6;
    }

    /// <summary>
    /// Resolves and renders Paste Structure input from SMILES, InChI, KET, checksum-validated CAS,
    /// or chemical name, classifying whether user confirmation is required before insertion.
    /// </summary>
    public static bool TryResolveInput(
        string? rawInput,
        RenderOptions? options,
        out PasteStructureResolution? resolution,
        bool resolvePubChem = true)
        => TryResolveInput(rawInput, options, out resolution, out _, resolvePubChem);

    /// <summary>
    /// Resolves and renders Paste Structure input, reporting <paramref name="blockedByOffline"/> when
    /// a plausible chemical name or valid CAS number was not in the local offline catalog and
    /// external PubChem lookup is blocked by the active network policy.
    /// </summary>
    public static bool TryResolveInput(
        string? rawInput,
        RenderOptions? options,
        out PasteStructureResolution? resolution,
        out bool blockedByOffline,
        bool resolvePubChem = true)
    {
        resolution = null;
        blockedByOffline = false;
        if (string.IsNullOrWhiteSpace(rawInput))
            return false;

        var trimmed = MoleculeRenderer.IsMolBlock(rawInput) ? rawInput!.TrimEnd() : rawInput!.Trim();
        if (MoleculeRenderer.TryRenderStructure(trimmed, options, out var pngBytes, out var ket, out var smiles) &&
            pngBytes != null)
        {
            var kind = IsAmbiguousPlainAlphaSmiles(trimmed)
                ? PasteStructureSourceKind.AmbiguousSmiles
                : PasteStructureSourceKind.ExplicitStructure;

            var info = MoleculePropertyCalculator.TryGetMoleculeInfo(smiles ?? trimmed);
            resolution = new PasteStructureResolution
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

        var isCas = OfflineCompoundCatalog.IsValidCasNumber(trimmed);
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

        var molInfo = MoleculePropertyCalculator.TryGetMoleculeInfo(smiles ?? resolvedSmiles);
        var resolvedName = "";
        if (!isCas)
        {
            try
            {
                resolvedName = PubChemResolver.ResolveCompoundOffline(smiles ?? resolvedSmiles).CompoundName;
            }
            catch { }
        }

        resolution = new PasteStructureResolution
        {
            OriginalInput = trimmed,
            SourceKind = isCas ? PasteStructureSourceKind.ValidatedCas : PasteStructureSourceKind.ChemicalName,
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
    /// Handles an interactive Paste Structure candidate that was blocked by Offline Mode,
    /// showing an administrator lock notice or offering a 1-click "Enable Online Lookup &amp; Retry" prompt.
    /// </summary>
    public static bool TryHandleOfflineBlocked(
        string candidate,
        RenderOptions? options,
        IntPtr ownerHwnd,
        out PasteStructureResolution? resolution)
    {
        resolution = null;
        var trimmed = candidate?.Trim() ?? "";
        if (string.IsNullOrEmpty(trimmed)) return false;

        if (NetworkPolicyManager.IsPolicyLocked)
        {
            DialogHelper.ShowInfo(
                $"\"{trimmed}\" is not in the built-in 115-compound offline catalog.\n\n" +
                $"Online PubChem lookup is disabled by {NetworkPolicyManager.PolicyLockReason}.",
                ownerHwnd);
            return false;
        }

        if (NetworkPolicyManager.IsOnlineEnabled && !NetworkPolicyManager.AllowPubChemLookup)
        {
            DialogHelper.ShowInfo(
                $"\"{trimmed}\" is not in the built-in 115-compound offline catalog.\n\n" +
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
        if (TryResolveInput(trimmed, options, out var retryRes, out _, resolvePubChem: true) &&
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

    public static bool ConfirmIfNeeded(PasteStructureResolution? resolution, IntPtr ownerHwnd)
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
        if (resolution.SourceKind == PasteStructureSourceKind.AmbiguousSmiles)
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
    /// Evaluates prioritized tag-less Paste Structure candidates lazily without host-specific placement tags.
    /// </summary>
    public static PasteStructureOutcome ResolveCandidates(
        IReadOnlyList<PasteStructureCandidate> candidates,
        RenderOptions? options,
        IntPtr ownerHwnd,
        out PasteStructureResolution? resolution)
    {
        if (candidates == null || candidates.Count == 0)
        {
            resolution = null;
            return PasteStructureOutcome.NotFound;
        }

        var tagged = new PasteStructureCandidate<int>[candidates.Count];
        for (int i = 0; i < candidates.Count; i++)
        {
            var c = candidates[i];
            tagged[i] = c.TextProvider != null
                ? new PasteStructureCandidate<int>(c.TextProvider, i)
                : new PasteStructureCandidate<int>(c.Text, i);
        }

        return ResolveCandidates(tagged, options, ownerHwnd, out resolution, out _);
    }

    /// <summary>
    /// Evaluates prioritized tagged Paste Structure candidates lazily (e.g., active selection, shape text, clipboard),
    /// deduplicating identical strings, prompting for ambiguous/name confirmation, and retrying the first
    /// offline-blocked chemical name candidate with an opt-in prompt when no candidate resolved offline.
    /// </summary>
    public static PasteStructureOutcome ResolveCandidates<TTag>(
        IReadOnlyList<PasteStructureCandidate<TTag>> candidates,
        RenderOptions? options,
        IntPtr ownerHwnd,
        out PasteStructureResolution? resolution,
        out TTag matchedTag)
    {
        resolution = null;
        matchedTag = default!;
        if (candidates == null || candidates.Count == 0)
            return PasteStructureOutcome.NotFound;

        var seen = new HashSet<string>(StringComparer.Ordinal);
        string? offlineBlockedCandidate = null;
        TTag offlineBlockedTag = default!;

        foreach (var item in candidates)
        {
            var rawText = item.ResolveRawText();
            var text = rawText == null ? null : (MoleculeRenderer.IsMolBlock(rawText) ? rawText.TrimEnd() : rawText.Trim());
            if (string.IsNullOrEmpty(text) || !seen.Add(text!))
                continue;

            if (TryResolveInput(text, options, out var res, out var blocked) &&
                res != null && res.PngBytes != null && res.PngBytes.Length > 0)
            {
                if (!ConfirmIfNeeded(res, ownerHwnd))
                    return PasteStructureOutcome.HandledOrCancelled;

                resolution = res;
                matchedTag = item.Tag;
                return PasteStructureOutcome.Resolved;
            }

            if (blocked && offlineBlockedCandidate == null)
            {
                offlineBlockedCandidate = text;
                offlineBlockedTag = item.Tag;
            }
        }

        if (!string.IsNullOrEmpty(offlineBlockedCandidate))
        {
            if (TryHandleOfflineBlocked(offlineBlockedCandidate!, options, ownerHwnd, out var retryRes) &&
                retryRes != null && retryRes.PngBytes != null && retryRes.PngBytes.Length > 0 &&
                ConfirmIfNeeded(retryRes, ownerHwnd))
            {
                resolution = retryRes;
                matchedTag = offlineBlockedTag;
                return PasteStructureOutcome.Resolved;
            }
            return PasteStructureOutcome.HandledOrCancelled;
        }

        return PasteStructureOutcome.NotFound;
    }

    /// <summary>
    /// Renders Paste Structure input from SMILES, InChI, KET, or chemical name/CAS (with offline dictionary + optional PubChem lookup).
    /// </summary>
    public static bool TryRenderInput(
        string? rawInput,
        RenderOptions? options,
        out byte[]? pngBytes,
        out string? ket,
        out string? smiles,
        bool resolvePubChem = true)
    {
        if (TryResolveInput(rawInput, options, out var res, resolvePubChem) && res != null)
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
}
