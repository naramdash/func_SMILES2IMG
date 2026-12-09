using System;
using System.Collections.Generic;
using com.epam.indigo;
using Smiles2Img.Network;

namespace Smiles2Img.Rendering;

public static partial class MoleculeRenderer
{
    private const int InfoCacheCapacity = 8192;
    private static readonly object InfoCacheLock = new();
    private static readonly Dictionary<string, LinkedListNode<(string Key, MoleculeInfo? Value)>> InfoCacheMap = new(StringComparer.Ordinal);
    private static readonly LinkedList<(string Key, MoleculeInfo? Value)> InfoCacheLru = new();

    private static string BuildInfoCacheKey(string input)
    {
        // Avoid pinning multi-kilobyte KET JSON strings directly as cache dictionary keys.
        if (input.Length <= 256)
            return input;
        return $"H:{input.Length}:{ComputeFnv1a64Hex(input)}";
    }

    internal static string ComputeFnv1a64Hex(string text)
    {
        ulong hash = 14695981039346656037UL;
        for (int i = 0; i < text.Length; i++)
        {
            hash ^= text[i];
            hash *= 1099511628211UL;
        }
        return hash.ToString("X16");
    }

    private static bool TryGetCachedInfo(string input, out MoleculeInfo? value)
    {
        var key = BuildInfoCacheKey(input);
        lock (InfoCacheLock)
        {
            if (InfoCacheMap.TryGetValue(key, out var node))
            {
                if (node != InfoCacheLru.First)
                {
                    InfoCacheLru.Remove(node);
                    InfoCacheLru.AddFirst(node);
                }
                value = node.Value.Value;
                return true;
            }
        }
        value = null;
        return false;
    }

    private static void PutCachedInfo(string input, MoleculeInfo? value)
    {
        var key = BuildInfoCacheKey(input);
        lock (InfoCacheLock)
        {
            if (InfoCacheMap.TryGetValue(key, out var existing))
            {
                existing.Value = (key, value);
                if (existing != InfoCacheLru.First)
                {
                    InfoCacheLru.Remove(existing);
                    InfoCacheLru.AddFirst(existing);
                }
                return;
            }

            if (InfoCacheMap.Count >= InfoCacheCapacity && InfoCacheLru.Last != null)
            {
                var oldest = InfoCacheLru.Last;
                InfoCacheLru.RemoveLast();
                InfoCacheMap.Remove(oldest.Value.Key);
            }

            var node = new LinkedListNode<(string, MoleculeInfo?)>((key, value));
            InfoCacheLru.AddFirst(node);
            InfoCacheMap[key] = node;
        }
    }

    /// <summary>
    /// Transition metals (Groups 3–12), Lanthanides, and Actinides where empirical organic
    /// Wildman-Crippen LogP and Ertl TPSA atom contributions are physically unparameterized.
    /// Organic metalloids (B, Si, Se, etc.) remain enabled.
    /// </summary>
    internal static bool IsTransitionOrInnerTransitionMetal(int atomicNumber) =>
        (atomicNumber >= 21 && atomicNumber <= 30) ||
        (atomicNumber >= 39 && atomicNumber <= 48) ||
        (atomicNumber >= 57 && atomicNumber <= 80) ||
        (atomicNumber >= 89 && atomicNumber <= 112);

    public static MoleculeInfo? TryGetMoleculeInfo(string? structureOrSmiles, bool resolvePubChem = false)
    {
        var input = StripStructurePrefixes(structureOrSmiles, out var fallbackSmiles);
        if (string.IsNullOrWhiteSpace(input))
            input = fallbackSmiles ?? "";

        if (string.IsNullOrWhiteSpace(input)) return null;

        var result = TryGetMoleculeInfoCore(input, resolvePubChem);
        if (result == null && !string.IsNullOrWhiteSpace(fallbackSmiles))
            result = TryGetMoleculeInfoCore(fallbackSmiles!, resolvePubChem);
        return result;
    }

    private static MoleculeInfo? TryGetMoleculeInfoCore(string input, bool resolvePubChem)
    {
        // Stage 1: always reuse offline cheminformatics computation from the bounded LRU cache.
        if (!TryGetCachedInfo(input, out var offlineInfo))
        {
            offlineInfo = ComputeMoleculeInfoCore(input);
            PutCachedInfo(input, offlineInfo);
        }

        if (offlineInfo == null)
            return null;

        if (!resolvePubChem || offlineInfo.IsReaction || offlineInfo.HasQueryOrDummyAtoms || string.IsNullOrWhiteSpace(offlineInfo.Smiles))
            return offlineInfo;

        // Stage 2: layer PubChem/offline catalog name resolution onto a copy without mutating cached DTO.
        var resolved = PubChemResolver.ResolveCompound(offlineInfo.Smiles);
        if (string.IsNullOrEmpty(resolved.CompoundName) && string.IsNullOrEmpty(resolved.IupacName))
            return offlineInfo;

        return CloneWithNames(offlineInfo, resolved.CompoundName, resolved.IupacName);
    }

    /// <summary>
    /// Returns a copy of <paramref name="info"/> enriched with compound/IUPAC names from the built-in
    /// offline catalog or local 30-day cache only (zero network requests).
    /// </summary>
    public static MoleculeInfo AttachLocalCompoundName(MoleculeInfo info)
    {
        if (info == null || info.IsReaction || info.IsMacromolecule || info.HasQueryOrDummyAtoms || string.IsNullOrWhiteSpace(info.Smiles))
            return info!;
        if (!string.IsNullOrWhiteSpace(info.CompoundName) || !string.IsNullOrWhiteSpace(info.IupacName))
            return info;

        var resolved = PubChemResolver.ResolveCompoundOffline(info.Smiles);
        if (string.IsNullOrEmpty(resolved.CompoundName) && string.IsNullOrEmpty(resolved.IupacName))
            return info;

        return CloneWithNames(info, resolved.CompoundName, resolved.IupacName);
    }

    private static MoleculeInfo CloneWithNames(MoleculeInfo source, string compoundName, string iupacName)
    {
        var clone = new MoleculeInfo
        {
            CompoundName = compoundName,
            IupacName = iupacName,
            IsMacromolecule = source.IsMacromolecule,
            HasQueryOrDummyAtoms = source.HasQueryOrDummyAtoms,
            Formula = source.Formula,
            MolecularWeight = source.MolecularWeight,
            ExactMass = source.ExactMass,
            LogP = source.LogP,
            HasLogP = source.HasLogP,
            Tpsa = source.Tpsa,
            HasTpsa = source.HasTpsa,
            TpsaWithSP = source.TpsaWithSP,
            HasTpsaWithSP = source.HasTpsaWithSP,
            HeavyAtomCount = source.HeavyAtomCount,
            RingCount = source.RingCount,
            AromaticRingCount = source.AromaticRingCount,
            Fsp3 = source.Fsp3,
            Smiles = source.Smiles,
            IsReaction = source.IsReaction
        };
        clone.CopyInchiStateFrom(source);
        return clone;
    }

    /// <summary>
    /// Uses Indigo exclusively to parse Ketcher KET JSON and bridge single-molecule structures
    /// to an MDL Molfile block so RDKit performs all descriptor, SMARTS, and identifier computations
    /// with 100% parity against SMILES and InChI inputs.
    /// </summary>
    internal static bool TryBridgeKetToMolBlock(
        string ketInput,
        out string? molBlock,
        out bool isReaction,
        out string? reactionSmiles,
        out bool hasIndigoQueryOrDummy,
        out string? fallbackSmiles)
    {
        molBlock = null;
        isReaction = false;
        reactionSmiles = null;
        hasIndigoQueryOrDummy = false;
        fallbackSmiles = null;

        var cleanKet = CleanKet(ketInput);
        if (string.IsNullOrWhiteSpace(cleanKet)) return false;

        try
        {
            var session = GetSession();
            var indigo = session.Indigo;

            IndigoObject? mol = null;
            try { mol = indigo.loadMolecule(cleanKet); }
            catch { }

            if (mol != null)
            {
                using (mol)
                {
                    if (mol.countAtoms() <= 0)
                        return false;

                    foreach (IndigoObject atom in mol.iterateAtoms())
                    {
                        using (atom)
                        {
                            if (atom.isPseudoatom() || atom.isRSite() || atom.isTemplateAtom())
                            {
                                hasIndigoQueryOrDummy = true;
                                break;
                            }
                        }
                    }

                    try { indigo.setOption("molfile-saving-mode", "auto"); } catch { }
                    try { molBlock = mol.molfile(); } catch { }
                    if (hasIndigoQueryOrDummy || string.IsNullOrWhiteSpace(molBlock))
                    {
                        try { fallbackSmiles = mol.canonicalSmiles() ?? mol.smiles(); }
                        catch { try { fallbackSmiles = mol.smiles(); } catch { } }
                    }
                    return !string.IsNullOrWhiteSpace(molBlock) || hasIndigoQueryOrDummy;
                }
            }

            try
            {
                using var rxn = indigo.loadReaction(cleanKet);
                if (CountReactionAtoms(rxn) > 0)
                {
                    isReaction = true;
                    try { reactionSmiles = rxn.smiles() ?? ""; } catch { reactionSmiles = ""; }
                    return !string.IsNullOrEmpty(reactionSmiles);
                }
            }
            catch { }
        }
        catch { }

        return false;
    }

    internal static bool TryPrepareRdkitInput(
        string input,
        out string rdkitInput,
        out int rdkitFormat,
        out bool isReaction,
        out string? reactionSmiles,
        out bool hasIndigoQueryOrDummy,
        out string? fallbackSmiles)
    {
        rdkitInput = "";
        rdkitFormat = NativeRdkit.FormatSmiles;
        isReaction = false;
        reactionSmiles = null;
        hasIndigoQueryOrDummy = false;
        fallbackSmiles = null;

        if (string.IsNullOrWhiteSpace(input)) return false;

        if (IsCdxml(input))
        {
            if (!TryConvertCdxmlToKetAndSmiles(input, out var cdxmlKet, out var cdxmlSmiles))
                return false;
            var bridged = !string.IsNullOrWhiteSpace(cdxmlKet) ? cdxmlKet! : (cdxmlSmiles ?? "");
            if (string.IsNullOrWhiteSpace(bridged))
                return false;
            return TryPrepareRdkitInput(bridged, out rdkitInput, out rdkitFormat, out isReaction, out reactionSmiles, out hasIndigoQueryOrDummy, out fallbackSmiles);
        }

        if (IsKet(input))
        {
            if (!TryBridgeKetToMolBlock(input, out var molBlock, out isReaction, out reactionSmiles, out hasIndigoQueryOrDummy, out fallbackSmiles))
                return false;
            if (isReaction)
                return true;
            if (!string.IsNullOrWhiteSpace(molBlock))
            {
                rdkitInput = molBlock!;
                rdkitFormat = NativeRdkit.FormatMolBlock;
                return true;
            }
            return hasIndigoQueryOrDummy;
        }

        if (IsInchi(input))
        {
            rdkitInput = NormalizeInchi(input);
            rdkitFormat = NativeRdkit.FormatInchi;
            return true;
        }

        if (IsReactionSmiles(input))
        {
            try
            {
                var session = GetSession();
                using var rxn = session.Indigo.loadReaction(input);
                if (CountReactionAtoms(rxn) > 0)
                {
                    isReaction = true;
                    try { reactionSmiles = rxn.smiles() ?? ""; } catch { reactionSmiles = ""; }
                    return !string.IsNullOrEmpty(reactionSmiles);
                }
            }
            catch { }
            return false;
        }

        if (IsSingleLineSmilesCandidate(input) && !HasValidSmilesBrackets(input))
            return false;

        if (input.IndexOf("M  END", StringComparison.Ordinal) >= 0)
        {
            rdkitInput = input;
            rdkitFormat = NativeRdkit.FormatMolBlock;
            return true;
        }

        rdkitInput = input;
        rdkitFormat = NativeRdkit.FormatSmiles;
        return true;
    }

    internal static string? TryComputeInchiViaIndigoFallback(string originalInput)
    {
        try
        {
            var session = GetSession();
            using var mol = IsKet(originalInput)
                ? session.Indigo.loadMolecule(CleanKet(originalInput))
                : session.Indigo.loadMolecule(originalInput);
            if (mol.countAtoms() <= 0) return null;
            var res = session.Inchi.getInchi(mol);
            return !string.IsNullOrWhiteSpace(res) && res.StartsWith("InChI=", StringComparison.Ordinal) ? res : null;
        }
        catch
        {
            return null;
        }
    }

    private static MoleculeInfo? ComputeMoleculeInfoCore(string input)
    {
        if (!TryPrepareRdkitInput(
                input,
                out var rdkitInput,
                out var rdkitFormat,
                out var isReaction,
                out var reactionSmiles,
                out var hasIndigoQueryOrDummy,
                out var fallbackSmiles))
        {
            return null;
        }

        if (isReaction)
        {
            return new MoleculeInfo
            {
                Smiles = reactionSmiles ?? "",
                IsReaction = true
            };
        }

        if (string.IsNullOrWhiteSpace(rdkitInput))
        {
            if (hasIndigoQueryOrDummy)
            {
                return new MoleculeInfo
                {
                    HasQueryOrDummyAtoms = true,
                    Smiles = fallbackSmiles ?? "",
                    IsReaction = false
                };
            }
            return null;
        }

        if (NativeRdkit.TryAnalyze(rdkitInput, rdkitFormat, out var analysis, out var formula, out var canSmiles))
        {
            var hasQueryOrDummy = hasIndigoQueryOrDummy || analysis.HasQueryOrDummyAtoms != 0;

            double mw = 0;
            double exact = 0;
            double logP = 0;
            bool hasLogP = false;
            double tpsa = 0;
            bool hasTpsa = false;
            double tpsaWithSP = 0;
            bool hasTpsaWithSP = false;
            int heavyAtoms = 0;
            int rings = 0;
            int aromaticRings = 0;
            double fsp3 = 0.0;
            var resolvedFormula = "";

            if (!hasQueryOrDummy)
            {
                resolvedFormula = formula;
                mw = Math.Round(analysis.MolecularWeight, 4, MidpointRounding.AwayFromZero);
                exact = analysis.ExactMass;
                heavyAtoms = analysis.HeavyAtomCount;
                rings = analysis.RingCount;
                aromaticRings = analysis.AromaticRingCount;
                fsp3 = Math.Round(analysis.Fsp3, 2, MidpointRounding.AwayFromZero);

                if (analysis.HasLogP != 0)
                {
                    logP = Math.Round(analysis.LogP, 2, MidpointRounding.AwayFromZero);
                    if (logP == 0) logP = 0.0;
                    hasLogP = true;
                }
                if (analysis.HasTpsa != 0)
                {
                    tpsa = Math.Round(analysis.Tpsa, 2, MidpointRounding.AwayFromZero);
                    if (tpsa == 0) tpsa = 0.0;
                    hasTpsa = true;
                }
                if (analysis.HasTpsaWithSP != 0)
                {
                    tpsaWithSP = Math.Round(analysis.TpsaWithSP, 2, MidpointRounding.AwayFromZero);
                    if (tpsaWithSP == 0) tpsaWithSP = 0.0;
                    hasTpsaWithSP = true;
                }
            }

            var info = new MoleculeInfo
            {
                HasQueryOrDummyAtoms = hasQueryOrDummy,
                Formula = resolvedFormula,
                MolecularWeight = mw,
                ExactMass = exact,
                LogP = logP,
                HasLogP = hasLogP,
                Tpsa = tpsa,
                HasTpsa = hasTpsa,
                TpsaWithSP = tpsaWithSP,
                HasTpsaWithSP = hasTpsaWithSP,
                HeavyAtomCount = heavyAtoms,
                RingCount = rings,
                AromaticRingCount = aromaticRings,
                Fsp3 = fsp3,
                Smiles = !string.IsNullOrEmpty(canSmiles) ? canSmiles : (fallbackSmiles ?? ""),
                IsReaction = false
            };

            if (!hasQueryOrDummy)
            {
                var capturedRdkitInput = rdkitInput;
                var capturedRdkitFormat = rdkitFormat;
                var capturedOriginalInput = input;
                info.AttachLazyInchiResolver(() =>
                {
                    if (capturedRdkitFormat == NativeRdkit.FormatInchi)
                    {
                        var key = NativeRdkit.TryInchiToInchiKey(capturedRdkitInput) ?? "";
                        return (capturedRdkitInput, key);
                    }

                    var inchi = NativeRdkit.TryToInchi(capturedRdkitInput, capturedRdkitFormat)
                        ?? TryComputeInchiViaIndigoFallback(capturedOriginalInput)
                        ?? "";
                    var inchiKey = !string.IsNullOrEmpty(inchi)
                        ? (NativeRdkit.TryInchiToInchiKey(inchi) ?? "")
                        : "";
                    return (inchi, inchiKey);
                });
            }

            return info;
        }

        if (hasIndigoQueryOrDummy)
        {
            return new MoleculeInfo
            {
                HasQueryOrDummyAtoms = true,
                Smiles = fallbackSmiles ?? "",
                IsReaction = false
            };
        }

        // Reaction fallback for non-canonical reaction strings that lack '>>' until parsed by Indigo.
        if (!IsKet(input) && !IsInchi(input) && input.IndexOf('>') >= 0)
        {
            try
            {
                var session = GetSession();
                using var rxn = session.Indigo.loadReaction(input);
                if (CountReactionAtoms(rxn) > 0)
                {
                    var rxnSmiles = "";
                    try { rxnSmiles = rxn.smiles() ?? ""; } catch { }
                    if (!string.IsNullOrEmpty(rxnSmiles))
                    {
                        return new MoleculeInfo
                        {
                            Smiles = rxnSmiles,
                            IsReaction = true
                        };
                    }
                }
            }
            catch { }
        }

        return null;
    }

    public static bool? IsSubstructureMatch(string? targetInput, string? queryInput)
    {
        if (string.IsNullOrWhiteSpace(targetInput) || string.IsNullOrWhiteSpace(queryInput))
            return null;

        var input = StripStructurePrefixes(targetInput, out _);
        if (string.IsNullOrWhiteSpace(input)) return null;

        try
        {
            if (!TryPrepareRdkitInput(
                    input,
                    out var rdkitTarget,
                    out var rdkitFormat,
                    out var isReaction,
                    out _,
                    out _,
                    out _))
            {
                return null;
            }

            if (isReaction || string.IsNullOrWhiteSpace(rdkitTarget))
                return null;

            return NativeRdkit.TrySubstructMatch(rdkitTarget, rdkitFormat, queryInput!.Trim(), useChirality: true);
        }
        catch
        {
            return null;
        }
    }

    // Retained exclusively for Indigo 2D rendering helpers (hl:<SMARTS> highlighting and align:<SMARTS> depiction).
    private static IndigoObject? TryLoadQueryForMatching(Indigo indigo, string query)
    {
        try
        {
            return indigo.loadSmarts(query);
        }
        catch
        {
            try
            {
                var q = indigo.loadQueryMolecule(query);
                try { q.aromatize(); } catch { }
                return q;
            }
            catch
            {
                return null;
            }
        }
    }
}
