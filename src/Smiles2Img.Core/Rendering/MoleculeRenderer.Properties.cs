using System;
using System.Collections.Generic;
using com.epam.indigo;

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

    private static MoleculeInfo CloneWithNames(MoleculeInfo source, string compoundName, string iupacName) =>
        new()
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
            InChI = source.InChI,
            InChIKey = source.InChIKey,
            IsReaction = source.IsReaction
        };

    private static MoleculeInfo? ComputeMoleculeInfoCore(string input)
    {
        if (IsSingleLineSmilesCandidate(input) && !HasValidSmilesBrackets(input))
            return null;

        try
        {
            var session = GetSession();
            var indigo = session.Indigo;
            var inchi = session.Inchi;

            try
            {
                IndigoObject? mol = null;
                try
                {
                    mol = IsInchi(input)
                        ? inchi.loadMolecule(NormalizeInchi(input))
                        : indigo.loadMolecule(input);
                }
                catch { }

                bool hasAtoms = false;
                try { hasAtoms = mol != null && mol.countAtoms() > 0; } catch { }
                if (!hasAtoms)
                {
                    try { mol?.Dispose(); } catch { }
                }
                else if (mol != null)
                {
                    using (mol)
                    {
                        if (!IsKet(input) && GetBadValenceError(mol) != null)
                            return null;

                        var hasQueryOrDummyAtoms = false;
                        var hasTransitionMetal = false;
                        foreach (IndigoObject atom in mol.iterateAtoms())
                        {
                            using (atom)
                            {
                                if (atom.isPseudoatom() || atom.isRSite() || atom.isTemplateAtom())
                                {
                                    hasQueryOrDummyAtoms = true;
                                    break;
                                }
                                if (!hasTransitionMetal && IsTransitionOrInnerTransitionMetal(atom.atomicNumber()))
                                    hasTransitionMetal = true;
                            }
                        }

                        var rawFormula = "";
                        double mw = 0;
                        double exact = 0;
                        int heavyAtoms = 0;
                        int rings = 0;
                        double logP = 0;
                        bool hasLogP = false;
                        double tpsa = 0;
                        bool hasTpsa = false;
                        double tpsaWithSP = 0;
                        bool hasTpsaWithSP = false;
                        int aromaticRings = 0;
                        double fsp3 = 0.0;
                        var canSmiles = "";

                        if (hasQueryOrDummyAtoms)
                        {
                            try { canSmiles = mol.canonicalSmiles() ?? mol.smiles() ?? ""; }
                            catch { try { canSmiles = mol.smiles() ?? ""; } catch { } }
                        }
                        else
                        {
                            try { rawFormula = mol.grossFormula()?.Replace(" ", "") ?? ""; } catch { }
                            try { mw = Math.Round(mol.molecularWeight(), 4, MidpointRounding.AwayFromZero); } catch { }
                            try { exact = mol.monoisotopicMass(); } catch { }
                            try { heavyAtoms = mol.countHeavyAtoms(); } catch { }
                            try { rings = mol.countSSSR(); } catch { }

                            using var analysisMol = mol.clone();
                            try { analysisMol.dearomatize(); } catch { }
                            try { analysisMol.aromatize(); } catch { }

                            if (!hasTransitionMetal)
                            {
                                try
                                {
                                    // Bypass Indigo.Net checkResult(double) negative-return bug via direct IndigoLib + GetLastIndigoError.
                                    indigo.setSessionID();
                                    IndigoLib.indigoSetErrorMessage("");
                                    double rawLogP = IndigoLib.indigoLogP(analysisMol.self);
                                    string err = NativeIndigo.GetLastIndigoError();
                                    if (string.IsNullOrEmpty(err) && !double.IsNaN(rawLogP) && !double.IsInfinity(rawLogP))
                                    {
                                        logP = Math.Round(rawLogP, 2, MidpointRounding.AwayFromZero);
                                        if (logP == 0) logP = 0.0;
                                        hasLogP = true;
                                    }
                                }
                                catch { }

                                try { tpsa = Math.Round((double)analysisMol.tpsa(false), 2, MidpointRounding.AwayFromZero); hasTpsa = true; } catch { }
                                try { tpsaWithSP = Math.Round((double)analysisMol.tpsa(true), 2, MidpointRounding.AwayFromZero); hasTpsaWithSP = true; } catch { }
                            }

                            try
                            {
                                foreach (IndigoObject ring in analysisMol.iterateSSSR())
                                {
                                    using (ring)
                                    {
                                        bool allAromatic = true;
                                        int bondCount = 0;
                                        foreach (IndigoObject b in ring.iterateBonds())
                                        {
                                            using (b)
                                            {
                                                bondCount++;
                                                if (b.bondOrder() != 4)
                                                {
                                                    allAromatic = false;
                                                    break;
                                                }
                                            }
                                        }
                                        if (bondCount > 0 && allAromatic)
                                            aromaticRings++;
                                    }
                                }

                                int totalCarbons = 0;
                                int sp3Carbons = 0;
                                foreach (IndigoObject atom in analysisMol.iterateAtoms())
                                {
                                    using (atom)
                                    {
                                        if (!atom.isPseudoatom() && !atom.isRSite() && !atom.isTemplateAtom() && atom.atomicNumber() == 6)
                                        {
                                            totalCarbons++;
                                            if (string.Equals(atom.getHybridizationStr(), "SP3", StringComparison.OrdinalIgnoreCase))
                                                sp3Carbons++;
                                        }
                                    }
                                }
                                if (totalCarbons > 0)
                                    fsp3 = Math.Round((double)sp3Carbons / totalCarbons, 2, MidpointRounding.AwayFromZero);
                            }
                            catch { }

                            try { canSmiles = analysisMol.canonicalSmiles() ?? mol.canonicalSmiles() ?? ""; }
                            catch { try { canSmiles = mol.canonicalSmiles() ?? mol.smiles() ?? ""; } catch { } }
                        }

                        string canInchi = "";
                        string canInchiKey = "";
                        try
                        {
                            if (IsInchi(input))
                            {
                                canInchi = NormalizeInchi(input);
                                canInchiKey = inchi.getInchiKey(canInchi) ?? "";
                            }
                            else if (!hasQueryOrDummyAtoms)
                            {
                                canInchi = inchi.getInchi(mol) ?? "";
                                if (!string.IsNullOrEmpty(canInchi))
                                    canInchiKey = inchi.getInchiKey(canInchi) ?? "";
                            }
                        }
                        catch { }

                        return new MoleculeInfo
                        {
                            HasQueryOrDummyAtoms = hasQueryOrDummyAtoms,
                            Formula = rawFormula,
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
                            Smiles = canSmiles,
                            InChI = canInchi,
                            InChIKey = canInchiKey,
                            IsReaction = false
                        };
                    }
                }
            }
            catch { }

            try
            {
                using var rxn = indigo.loadReaction(input);
                var totalAtoms = CountReactionAtoms(rxn);
                if (totalAtoms > 0)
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
        catch { }

        return null;
    }

    public static bool? IsSubstructureMatch(string? targetInput, string? queryInput)
    {
        if (string.IsNullOrWhiteSpace(targetInput) || string.IsNullOrWhiteSpace(queryInput))
            return null;

        try
        {
            var session = GetSession();
            var indigo = session.Indigo;
            using var targetMol = TryLoadMoleculeForAnalysis(session, targetInput!);
            if (targetMol == null) return null;

            try { targetMol.dearomatize(); } catch { }
            try { targetMol.aromatize(); } catch { }

            var queryObj = session.GetOrLoadCachedQuery(queryInput!.Trim());
            if (queryObj == null) return null;

            using var matcher = indigo.substructureMatcher(targetMol);
            using var match = matcher.match(queryObj);
            return match != null;
        }
        catch
        {
            return null;
        }
    }

    private static IndigoObject? TryLoadMoleculeForAnalysis(IndigoSession session, string rawInput)
    {
        var input = StripStructurePrefixes(rawInput, out _);
        if (string.IsNullOrWhiteSpace(input)) return null;
        if (IsSingleLineSmilesCandidate(input) && !HasValidSmilesBrackets(input)) return null;

        try
        {
            if (IsInchi(input))
            {
                var m = session.Inchi.loadMolecule(NormalizeInchi(input));
                if (m.countAtoms() > 0) return m;
                m.Dispose();
                return null;
            }
            else
            {
                var m = session.Indigo.loadMolecule(input);
                if (m.countAtoms() > 0)
                {
                    if (!IsKet(input) && GetBadValenceError(m) != null)
                    {
                        m.Dispose();
                        return null;
                    }
                    return m;
                }
                m.Dispose();
                return null;
            }
        }
        catch
        {
            return null;
        }
    }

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
