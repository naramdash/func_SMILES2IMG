using System;
using com.epam.indigo;
using Smiles2Img.Common;

namespace Smiles2Img.Rendering;

/// <summary>
/// Format conversion, cross-engine bridging (KET/CDXML via Indigo -> MolBlock -> RDKit),
/// and strict Excel formula validation (rejecting non-SMILES KET canvas elements).
/// </summary>
public static partial class StructureConverter
{
    /// <summary>
    /// Lightweight offline structure validation and normalization without rendering a PNG bitmap.
    /// Avoids wasted 2D rasterization in Ketcher preloading, PasteStructure classification, and copy actions.
    /// </summary>
    public static bool TryResolveStructurePayload(string? rawInput, out string? ket, out string? smiles)
    {
        ket = null;
        smiles = null;

        var input = MoleculeRenderer.StripStructurePrefixes(rawInput, out var embeddedSmiles);
        if (string.IsNullOrWhiteSpace(input)) return false;

        if (MoleculeRenderer.HasCdxPrefix(input))
        {
            if (TryConvertCdxBase64ToKetAndSmiles(input, out var cdxKet, out var cdxSmiles))
            {
                ket = cdxKet;
                smiles = !string.IsNullOrWhiteSpace(embeddedSmiles) ? embeddedSmiles : (cdxSmiles ?? "");
                return true;
            }
            return false;
        }

        if (MoleculeRenderer.IsCdxml(input))
        {
            if (TryConvertCdxmlToKetAndSmiles(input, out var cdxmlKet, out var cdxmlSmiles))
            {
                ket = cdxmlKet;
                smiles = !string.IsNullOrWhiteSpace(embeddedSmiles) ? embeddedSmiles : (cdxmlSmiles ?? "");
                return true;
            }
            return false;
        }

        if (MoleculeRenderer.IsMolBlock(input))
        {
            if (TryConvertMolBlockToKetAndSmiles(input, out var molKet, out var molSmiles))
            {
                ket = molKet;
                smiles = !string.IsNullOrWhiteSpace(embeddedSmiles) ? embeddedSmiles : (molSmiles ?? "");
                return true;
            }
            return false;
        }

        if (MoleculeRenderer.IsKet(input))
        {
            var cleanKet = MoleculeRenderer.CleanKet(input);
            if (TryBridgeKetToMolBlock(cleanKet, out var molBlock, out var isReaction, out var rxnSmiles, out _, out var fallbackSmiles))
            {
                ket = cleanKet;
                if (!string.IsNullOrWhiteSpace(embeddedSmiles))
                {
                    smiles = embeddedSmiles;
                }
                else if (isReaction)
                {
                    smiles = rxnSmiles ?? "";
                }
                else
                {
                    smiles = (!string.IsNullOrWhiteSpace(molBlock) ? NativeRdkit.TryToSmiles(molBlock!, NativeRdkit.FormatMolBlock) : null)
                        ?? fallbackSmiles
                        ?? "";
                }
                return true;
            }
            return false;
        }

        if (MoleculeRenderer.IsInchi(input))
        {
            var normalizedInchi = MoleculeRenderer.NormalizeInchi(input);
            var converted = TryConvertToSmiles(normalizedInchi);
            if (!string.IsNullOrEmpty(converted))
            {
                smiles = converted;
                return true;
            }
            return false;
        }

        if (MoleculeRenderer.IsSingleLineSmilesCandidate(input) && !MoleculeRenderer.HasValidSmilesBrackets(input))
            return false;

        try
        {
            if (MoleculeRenderer.IsReactionSmiles(input))
            {
                using var lease = MoleculeRenderer.BorrowSession();
                var session = lease.Session;
                using var rxn = MoleculeRenderer.ParseReaction(session.Indigo, input, out _);
                smiles = input;
                return true;
            }

            if (NativeRdkit.Validate(input, NativeRdkit.FormatSmiles))
            {
                smiles = input;
                return true;
            }
        }
        catch { }

        return false;
    }

    public static string? TryConvertToSmiles(string? input)
    {
        if (string.IsNullOrWhiteSpace(input)) return null;
        var trimmed = MoleculeRenderer.StripStructurePrefixes(input, out _);
        if (string.IsNullOrWhiteSpace(trimmed)) return null;

        if (MoleculeRenderer.HasCdxPrefix(trimmed))
        {
            return TryConvertCdxBase64ToKetAndSmiles(trimmed, out _, out var cdxSmiles) && !string.IsNullOrWhiteSpace(cdxSmiles)
                ? cdxSmiles
                : null;
        }

        if (MoleculeRenderer.IsCdxml(trimmed))
        {
            return TryConvertCdxmlToKetAndSmiles(trimmed, out _, out var cdxmlSmiles) && !string.IsNullOrWhiteSpace(cdxmlSmiles)
                ? cdxmlSmiles
                : null;
        }

        if (MoleculeRenderer.IsMolBlock(trimmed))
        {
            return TryConvertMolBlockToKetAndSmiles(trimmed, out _, out var molSmiles) && !string.IsNullOrWhiteSpace(molSmiles)
                ? molSmiles
                : null;
        }

        if (MoleculeRenderer.IsKet(trimmed))
        {
            if (!TryBridgeKetToMolBlock(trimmed, out var molBlock, out var isReaction, out var rxnSmiles, out _, out var fallbackSmiles))
                return null;
            if (isReaction)
                return !string.IsNullOrWhiteSpace(rxnSmiles) ? rxnSmiles : null;
            if (!string.IsNullOrWhiteSpace(molBlock))
            {
                var rdkitSmi = NativeRdkit.TryToSmiles(molBlock!, NativeRdkit.FormatMolBlock);
                if (!string.IsNullOrWhiteSpace(rdkitSmi))
                    return rdkitSmi;
            }
            return !string.IsNullOrWhiteSpace(fallbackSmiles) ? fallbackSmiles : null;
        }

        if (MoleculeRenderer.IsInchi(trimmed))
            return NativeRdkit.TryToSmiles(MoleculeRenderer.NormalizeInchi(trimmed), NativeRdkit.FormatInchi);

        if (MoleculeRenderer.IsSingleLineSmilesCandidate(trimmed) && !MoleculeRenderer.HasValidSmilesBrackets(trimmed))
            return null;

        return NativeRdkit.TryToSmiles(trimmed, NativeRdkit.FormatSmiles);
    }

    /// <summary>
    /// Converts SMILES, InChI, or reaction SMILES to Ketcher KET JSON via EPAM Indigo
    /// (retained on Indigo because KET is EPAM Ketcher's native diagram serialization format).
    /// </summary>
    public static string? TryConvertToKet(string? input)
    {
        if (string.IsNullOrWhiteSpace(input)) return null;
        var trimmed = MoleculeRenderer.StripStructurePrefixes(input, out _);
        if (string.IsNullOrWhiteSpace(trimmed)) return null;

        if (MoleculeRenderer.HasCdxPrefix(trimmed))
        {
            return TryConvertCdxBase64ToKetAndSmiles(trimmed, out var cdxKet, out _) && !string.IsNullOrWhiteSpace(cdxKet)
                ? cdxKet
                : null;
        }

        if (MoleculeRenderer.IsCdxml(trimmed))
        {
            return TryConvertCdxmlToKetAndSmiles(trimmed, out var cdxmlKet, out _) && !string.IsNullOrWhiteSpace(cdxmlKet)
                ? cdxmlKet
                : null;
        }

        if (MoleculeRenderer.IsMolBlock(trimmed))
        {
            return TryConvertMolBlockToKetAndSmiles(trimmed, out var molKet, out _) && !string.IsNullOrWhiteSpace(molKet)
                ? molKet
                : null;
        }

        if (MoleculeRenderer.IsKet(trimmed))
            return CompactKet(trimmed);

        if (MoleculeRenderer.IsSingleLineSmilesCandidate(trimmed) && !MoleculeRenderer.HasValidSmilesBrackets(trimmed))
            return null;

        try
        {
            using var lease = MoleculeRenderer.BorrowSession();
            var session = lease.Session;
            IndigoObject? obj = null;
            var isReaction = false;
            try
            {
                obj = MoleculeRenderer.IsInchi(trimmed)
                    ? session.Inchi.loadMolecule(MoleculeRenderer.NormalizeInchi(trimmed))
                    : session.Indigo.loadMolecule(trimmed);
            }
            catch
            {
                try { obj = session.Indigo.loadReaction(trimmed); isReaction = true; } catch { }
            }

            if (obj != null)
            {
                using (obj)
                {
                    if (!isReaction && MoleculeRenderer.GetBadValenceError(obj) != null)
                        return null;

                    EnsureHorizontalKekuleLayoutIfNeeded(session.Indigo, obj);

                    var json = obj.json();
                    if (!string.IsNullOrWhiteSpace(json))
                        return CompactKet(json);
                }
            }
        }
        catch { }

        return null;
    }

    public static string? TryConvertToInchi(string? input)
    {
        if (string.IsNullOrWhiteSpace(input)) return null;
        var trimmed = MoleculeRenderer.StripStructurePrefixes(input, out _);
        if (string.IsNullOrWhiteSpace(trimmed)) return null;

        if (MoleculeRenderer.IsInchi(trimmed))
        {
            var normalized = MoleculeRenderer.NormalizeInchi(trimmed);
            return NativeRdkit.Validate(normalized, NativeRdkit.FormatInchi) ? normalized : null;
        }

        if (MoleculeRenderer.HasCdxPrefix(trimmed))
        {
            if (!TryConvertCdxBase64ToKetAndSmiles(trimmed, out var cdxKet, out var cdxSmiles))
                return null;
            if (!string.IsNullOrWhiteSpace(cdxKet))
                return TryConvertToInchi(cdxKet);
            return !string.IsNullOrWhiteSpace(cdxSmiles) ? TryConvertToInchi(cdxSmiles) : null;
        }

        if (MoleculeRenderer.IsCdxml(trimmed))
        {
            if (!TryConvertCdxmlToKetAndSmiles(trimmed, out var cdxmlKet, out var cdxmlSmiles))
                return null;
            if (!string.IsNullOrWhiteSpace(cdxmlKet))
                return TryConvertToInchi(cdxmlKet);
            return !string.IsNullOrWhiteSpace(cdxmlSmiles) ? TryConvertToInchi(cdxmlSmiles) : null;
        }

        if (MoleculeRenderer.IsKet(trimmed))
        {
            if (!TryBridgeKetToMolBlock(trimmed, out var molBlock, out var isReaction, out _, out var hasQuery, out _))
                return null;
            if (isReaction || hasQuery || string.IsNullOrWhiteSpace(molBlock))
                return null;

            return NativeRdkit.TryToInchi(molBlock!, NativeRdkit.FormatMolBlock)
                ?? (NativeRdkit.Validate(molBlock!, NativeRdkit.FormatMolBlock) ? TryComputeInchiViaIndigoFallback(trimmed) : null);
        }

        if (MoleculeRenderer.IsMolBlock(trimmed))
        {
            if (MoleculeRenderer.IsRxnBlock(trimmed)) return null;
            return NativeRdkit.TryToInchi(trimmed, NativeRdkit.FormatMolBlock)
                ?? (NativeRdkit.Validate(trimmed, NativeRdkit.FormatMolBlock) ? TryComputeInchiViaIndigoFallback(trimmed) : null);
        }

        if (MoleculeRenderer.IsSingleLineSmilesCandidate(trimmed) && !MoleculeRenderer.HasValidSmilesBrackets(trimmed))
            return null;

        var rdkitInchi = NativeRdkit.TryToInchi(trimmed, NativeRdkit.FormatSmiles);
        if (!string.IsNullOrEmpty(rdkitInchi))
            return rdkitInchi;

        // Graceful fallback for valid non-query organometallic complexes (e.g. dative Pt bonds)
        // where RDKit validates the structure cleanly but its InChI wrapper yields an empty string.
        if (NativeRdkit.TryAnalyze(trimmed, NativeRdkit.FormatSmiles, out var analysis, out _, out _) &&
            analysis.HasQueryOrDummyAtoms == 0)
        {
            return TryComputeInchiViaIndigoFallback(trimmed);
        }

        return null;
    }

    public static string? TryConvertToInchiKey(string? input)
    {
        if (string.IsNullOrWhiteSpace(input)) return null;
        var trimmed = MoleculeRenderer.StripStructurePrefixes(input, out _);
        if (string.IsNullOrWhiteSpace(trimmed)) return null;

        if (MoleculeRenderer.IsInchi(trimmed))
            return NativeRdkit.TryInchiToInchiKey(MoleculeRenderer.NormalizeInchi(trimmed));

        if (MoleculeRenderer.HasCdxPrefix(trimmed))
        {
            if (!TryConvertCdxBase64ToKetAndSmiles(trimmed, out var cdxKet, out var cdxSmiles))
                return null;
            if (!string.IsNullOrWhiteSpace(cdxKet))
                return TryConvertToInchiKey(cdxKet);
            return !string.IsNullOrWhiteSpace(cdxSmiles) ? TryConvertToInchiKey(cdxSmiles) : null;
        }

        if (MoleculeRenderer.IsCdxml(trimmed))
        {
            if (!TryConvertCdxmlToKetAndSmiles(trimmed, out var cdxmlKet, out var cdxmlSmiles))
                return null;
            if (!string.IsNullOrWhiteSpace(cdxmlKet))
                return TryConvertToInchiKey(cdxmlKet);
            return !string.IsNullOrWhiteSpace(cdxmlSmiles) ? TryConvertToInchiKey(cdxmlSmiles) : null;
        }

        if (MoleculeRenderer.IsKet(trimmed))
        {
            if (!TryBridgeKetToMolBlock(trimmed, out var molBlock, out var isReaction, out _, out var hasQuery, out _))
                return null;
            if (isReaction || hasQuery || string.IsNullOrWhiteSpace(molBlock))
                return null;

            var ketKey = NativeRdkit.TryToInchiKey(molBlock!, NativeRdkit.FormatMolBlock);
            if (!string.IsNullOrEmpty(ketKey))
                return ketKey;

            var fallbackInchi = NativeRdkit.Validate(molBlock!, NativeRdkit.FormatMolBlock)
                ? TryComputeInchiViaIndigoFallback(trimmed)
                : null;
            return !string.IsNullOrEmpty(fallbackInchi) ? NativeRdkit.TryInchiToInchiKey(fallbackInchi!) : null;
        }

        if (MoleculeRenderer.IsMolBlock(trimmed))
        {
            if (MoleculeRenderer.IsRxnBlock(trimmed)) return null;
            var molKey = NativeRdkit.TryToInchiKey(trimmed, NativeRdkit.FormatMolBlock);
            if (!string.IsNullOrEmpty(molKey)) return molKey;
            var molInchi = TryConvertToInchi(trimmed);
            return !string.IsNullOrEmpty(molInchi) ? NativeRdkit.TryInchiToInchiKey(molInchi!) : null;
        }

        if (MoleculeRenderer.IsSingleLineSmilesCandidate(trimmed) && !MoleculeRenderer.HasValidSmilesBrackets(trimmed))
            return null;

        var directKey = NativeRdkit.TryToInchiKey(trimmed, NativeRdkit.FormatSmiles);
        if (!string.IsNullOrEmpty(directKey))
            return directKey;

        var inchiStr = TryConvertToInchi(trimmed);
        return !string.IsNullOrEmpty(inchiStr) ? NativeRdkit.TryInchiToInchiKey(inchiStr!) : null;
    }

    /// <summary>
    /// Applies MoleculeRenderer.RenderCore's exact Kekule dearomatization and horizontal smart-layout
    /// whenever an Indigo molecule or reaction lacks 2D coordinates (e.g. SMILES / InChI inputs).
    /// Existing 2D coordinates (Molfile / KET / CDXML) are preserved untouched.
    /// </summary>
    private static void EnsureHorizontalKekuleLayoutIfNeeded(Indigo indigo, IndigoObject obj)
    {
        bool needsLayout;
        try { needsLayout = !obj.hasCoord(); }
        catch { needsLayout = true; }

        if (!needsLayout) return;

        try { indigo.setOption("smart-layout", "true"); } catch { }
        try { indigo.setOption("layout-orientation", "horizontal"); } catch { }
        try { obj.dearomatize(); } catch { }
        try { obj.layout(); } catch { }
    }

    /// <summary>
    /// Strips insignificant JSON whitespace from a Ketcher KET string for compact storage.
    /// </summary>
    public static string CompactKet(string? ket)
    {
        if (string.IsNullOrWhiteSpace(ket)) return "";
        try
        {
            var trimmed = ket!.Trim();
            bool hasPrefix = trimmed.StartsWith("KET:", StringComparison.OrdinalIgnoreCase);
            var jsonPart = hasPrefix ? trimmed.Substring(4).Trim() : trimmed;
            var obj = JsonHelper.DeserializeObject(jsonPart);
            var compacted = JsonHelper.Serialize(obj);
            return hasPrefix ? "KET:" + compacted : compacted;
        }
        catch
        {
            return ket!.Trim();
        }
    }
}
