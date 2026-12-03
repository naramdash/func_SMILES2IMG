using System;
using com.epam.indigo;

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
            try
            {
                var session = GetSession();
                IndigoObject? obj = null;
                bool isReaction = false;
                try { obj = session.Indigo.loadMolecule(cleanKet); }
                catch
                {
                    try { obj = session.Indigo.loadReaction(cleanKet); isReaction = true; } catch { }
                }

                if (obj != null)
                {
                    using (obj)
                    {
                        bool hasAtoms = isReaction ? CountReactionAtoms(obj) > 0 : obj.countAtoms() > 0;
                        if (hasAtoms)
                        {
                            ket = cleanKet;
                            if (!string.IsNullOrWhiteSpace(embeddedSmiles))
                                smiles = embeddedSmiles;
                            else
                            {
                                try { smiles = isReaction ? (obj.smiles() ?? "") : (obj.canonicalSmiles() ?? obj.smiles() ?? ""); }
                                catch { try { smiles = obj.smiles() ?? ""; } catch { smiles = ""; } }
                            }
                            return true;
                        }
                    }
                }
            }
            catch { }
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
            var session = GetSession();
            if (IsReactionSmiles(input))
            {
                using var rxn = ParseReaction(session.Indigo, input, out _);
                smiles = input;
                return true;
            }

            using var mol = Parse(session, input);
            smiles = input;
            return true;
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
            var cleanKet = CleanKet(trimmed);
            try
            {
                var session = GetSession();
                using var mol = session.Indigo.loadMolecule(cleanKet);
                if (mol.countAtoms() <= 0) return null;
                try { return mol.canonicalSmiles() ?? mol.smiles(); }
                catch { return mol.smiles(); }
            }
            catch
            {
                // KET may encode a reaction: return reaction SMILES if valid.
                try
                {
                    var session = GetSession();
                    using var rxn = session.Indigo.loadReaction(cleanKet);
                    if (CountReactionAtoms(rxn) > 0)
                        return rxn.smiles();
                }
                catch { }
            }
            return null;
        }

        if (IsInchi(trimmed))
        {
            try
            {
                var session = GetSession();
                using var mol = session.Inchi.loadMolecule(NormalizeInchi(trimmed));
                if (mol.countAtoms() <= 0) return null;
                return mol.canonicalSmiles() ?? mol.smiles();
            }
            catch { }
            return null;
        }

        if (IsSingleLineSmilesCandidate(trimmed) && !HasValidSmilesBrackets(trimmed))
            return null;

        try
        {
            var session = GetSession();
            using var mol = session.Indigo.loadMolecule(trimmed);
            if (mol.countAtoms() <= 0 || GetBadValenceError(mol) != null) return null;
            return mol.canonicalSmiles() ?? mol.smiles();
        }
        catch { }

        return null;
    }

    /// <summary>
    /// Computes Indigo's aromatized canonical SMILES matching ComputeMoleculeInfoCore() without
    /// calculating full descriptors or InChI. Used to index OfflineCatalog reverse lookup keys.
    /// </summary>
    internal static string? TryGetAromatizedCanonicalSmiles(string? smiles)
    {
        if (string.IsNullOrWhiteSpace(smiles)) return null;
        try
        {
            var session = GetSession();
            using var mol = session.Indigo.loadMolecule(smiles!.Trim());
            if (mol.countAtoms() <= 0) return null;
            try { mol.dearomatize(); } catch { }
            try { mol.aromatize(); } catch { }
            return mol.canonicalSmiles() ?? mol.smiles();
        }
        catch
        {
            return null;
        }
    }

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
            try
            {
                var session = GetSession();
                using var mol = session.Inchi.loadMolecule(normalized);
                return mol.countAtoms() > 0 ? normalized : null;
            }
            catch
            {
                return null;
            }
        }

        if (IsSingleLineSmilesCandidate(trimmed) && !HasValidSmilesBrackets(trimmed))
            return null;

        try
        {
            var session = GetSession();
            using var mol = session.Indigo.loadMolecule(trimmed);
            if (mol.countAtoms() <= 0 || (!IsKet(trimmed) && GetBadValenceError(mol) != null))
                return null;
            return session.Inchi.getInchi(mol);
        }
        catch { }

        return null;
    }

    public static string? TryConvertToInchiKey(string? input)
    {
        if (string.IsNullOrWhiteSpace(input)) return null;
        var trimmed = StripStructurePrefixes(input, out _);
        if (string.IsNullOrWhiteSpace(trimmed)) return null;

        // Fast path: reuse cached offline MoleculeInfo if already computed.
        if (TryGetCachedInfo(trimmed, out var cached) && cached != null && !string.IsNullOrEmpty(cached.InChIKey))
            return cached.InChIKey;

        var inchiStr = TryConvertToInchi(trimmed);
        if (string.IsNullOrEmpty(inchiStr)) return null;

        try
        {
            var session = GetSession();
            return session.Inchi.getInchiKey(inchiStr);
        }
        catch { }

        return null;
    }
}
