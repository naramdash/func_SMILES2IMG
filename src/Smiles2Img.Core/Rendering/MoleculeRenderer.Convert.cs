using System;
using com.epam.indigo;
using Smiles2Img.Office;

namespace Smiles2Img.Rendering;

public static partial class MoleculeRenderer
{
    /// <summary>
    /// Lightweight offline structure validation and normalization without rendering a PNG bitmap.
    /// Avoids wasted 2D rasterization in Ketcher preloading, QuickInsert classification, and copy actions.
    /// </summary>
    public static bool TryResolveStructurePayload(string? rawInput, out string? ket, out string? smiles)
    {
        ket = null;
        smiles = null;

        var input = StripStructurePrefixes(rawInput, out var embeddedSmiles);
        if (string.IsNullOrWhiteSpace(input)) return false;

        if (IsKet(input))
        {
            var cleanKet = CleanKet(input);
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

        if (IsInchi(input))
        {
            var normalizedInchi = NormalizeInchi(input);
            var converted = TryConvertToSmiles(normalizedInchi);
            if (!string.IsNullOrEmpty(converted))
            {
                smiles = converted;
                return true;
            }
            return false;
        }

        if (IsSingleLineSmilesCandidate(input) && !HasValidSmilesBrackets(input))
            return false;

        try
        {
            if (IsReactionSmiles(input))
            {
                var session = GetSession();
                using var rxn = ParseReaction(session.Indigo, input, out _);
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
        var trimmed = StripStructurePrefixes(input, out _);
        if (string.IsNullOrWhiteSpace(trimmed)) return null;

        if (IsKet(trimmed))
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

        if (IsInchi(trimmed))
            return NativeRdkit.TryToSmiles(NormalizeInchi(trimmed), NativeRdkit.FormatInchi);

        if (IsSingleLineSmilesCandidate(trimmed) && !HasValidSmilesBrackets(trimmed))
            return null;

        return NativeRdkit.TryToSmiles(trimmed, NativeRdkit.FormatSmiles);
    }

    /// <summary>
    /// Computes RDKit's canonical aromatized isomeric SMILES without calculating full descriptors or InChI.
    /// Used to index OfflineCatalog reverse lookup keys.
    /// </summary>
    internal static string? TryGetAromatizedCanonicalSmiles(string? smiles)
    {
        if (string.IsNullOrWhiteSpace(smiles)) return null;
        return NativeRdkit.TryToSmiles(smiles!.Trim(), NativeRdkit.FormatSmiles);
    }

    /// <summary>
    /// Converts SMILES, InChI, or reaction SMILES to Ketcher KET JSON via EPAM Indigo
    /// (retained on Indigo because KET is EPAM Ketcher's native diagram serialization format).
    /// </summary>
    public static string? TryConvertToKet(string? input)
    {
        if (string.IsNullOrWhiteSpace(input)) return null;
        var trimmed = StripStructurePrefixes(input, out _);
        if (string.IsNullOrWhiteSpace(trimmed)) return null;

        if (IsKet(trimmed))
            return StructureMetadata.CompactKet(trimmed);

        if (IsSingleLineSmilesCandidate(trimmed) && !HasValidSmilesBrackets(trimmed))
            return null;

        try
        {
            var session = GetSession();
            IndigoObject? obj = null;
            var isReaction = false;
            try
            {
                obj = IsInchi(trimmed)
                    ? session.Inchi.loadMolecule(NormalizeInchi(trimmed))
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
                    if (!isReaction && GetBadValenceError(obj) != null)
                        return null;

                    try
                    {
                        if (!obj.hasCoord())
                            obj.layout();
                    }
                    catch
                    {
                        try { obj.layout(); } catch { }
                    }

                    var json = obj.json();
                    if (!string.IsNullOrWhiteSpace(json))
                        return StructureMetadata.CompactKet(json);
                }
            }
        }
        catch { }

        return null;
    }

    public static string? TryConvertToInchi(string? input)
    {
        if (string.IsNullOrWhiteSpace(input)) return null;
        var trimmed = StripStructurePrefixes(input, out _);
        if (string.IsNullOrWhiteSpace(trimmed)) return null;

        if (IsInchi(trimmed))
        {
            var normalized = NormalizeInchi(trimmed);
            return NativeRdkit.Validate(normalized, NativeRdkit.FormatInchi) ? normalized : null;
        }

        if (IsKet(trimmed))
        {
            if (!TryBridgeKetToMolBlock(trimmed, out var molBlock, out var isReaction, out _, out var hasQuery, out _))
                return null;
            if (isReaction || hasQuery || string.IsNullOrWhiteSpace(molBlock))
                return null;

            return NativeRdkit.TryToInchi(molBlock!, NativeRdkit.FormatMolBlock)
                ?? (NativeRdkit.Validate(molBlock!, NativeRdkit.FormatMolBlock) ? TryComputeInchiViaIndigoFallback(trimmed) : null);
        }

        if (IsSingleLineSmilesCandidate(trimmed) && !HasValidSmilesBrackets(trimmed))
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
        var trimmed = StripStructurePrefixes(input, out _);
        if (string.IsNullOrWhiteSpace(trimmed)) return null;

        if (IsInchi(trimmed))
            return NativeRdkit.TryInchiToInchiKey(NormalizeInchi(trimmed));

        if (IsKet(trimmed))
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

        if (IsSingleLineSmilesCandidate(trimmed) && !HasValidSmilesBrackets(trimmed))
            return null;

        var directKey = NativeRdkit.TryToInchiKey(trimmed, NativeRdkit.FormatSmiles);
        if (!string.IsNullOrEmpty(directKey))
            return directKey;

        var inchiStr = TryConvertToInchi(trimmed);
        return !string.IsNullOrEmpty(inchiStr) ? NativeRdkit.TryInchiToInchiKey(inchiStr!) : null;
    }
}
