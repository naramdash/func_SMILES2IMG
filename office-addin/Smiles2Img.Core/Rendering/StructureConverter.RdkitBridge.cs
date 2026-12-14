using System;
using com.epam.indigo;

namespace Smiles2Img.Rendering;

/// <summary>
/// Cross-engine bridging from Indigo-parsed structures (KET, CDX, CDXML) to RDKit MolBlock/SMILES/InChI inputs.
/// </summary>
public static partial class StructureConverter
{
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

        var cleanKet = MoleculeRenderer.CleanKet(ketInput);
        if (string.IsNullOrWhiteSpace(cleanKet)) return false;

        try
        {
            using var lease = MoleculeRenderer.BorrowSession();
            var session = lease.Session;
            var indigo = session.Indigo;

            IndigoObject? mol = null;
            try { mol = indigo.loadMolecule(cleanKet); }
            catch { }

            if (mol != null)
            {
                using (mol)
                {
                    if (mol.countAtoms() > 0)
                    {
                        hasIndigoQueryOrDummy = IndigoIter.Any(mol.iterateAtoms(),
                            atom => atom.isPseudoatom() || atom.isRSite() || atom.isTemplateAtom());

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
            }

            try
            {
                using var rxn = indigo.loadReaction(cleanKet);
                if (MoleculeRenderer.CountReactionAtoms(rxn) > 0)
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

        // Single-pass Indigo bridge for ChemDraw binary CDX and CDXML directly to MolBlock/Reaction
        // without bouncing through intermediate KET JSON serialization + re-parsing.
        if (MoleculeRenderer.HasCdxPrefix(input))
        {
            if (!MoleculeRenderer.TryDecodeCdxBase64(input, out var cdxBytes) || cdxBytes == null)
                return false;
            return TryBridgeLoadedIndigoToRdkit(
                indigo => TryLoadIndigoMoleculeOrReaction(indigo, cdxBytes, out var rxnFlag) is { } loaded ? (loaded, rxnFlag) : (null, false),
                out rdkitInput, out rdkitFormat, out isReaction, out reactionSmiles, out hasIndigoQueryOrDummy, out fallbackSmiles);
        }

        if (MoleculeRenderer.IsCdxml(input))
        {
            var cleanCdxml = MoleculeRenderer.CleanCdxml(input);
            if (string.IsNullOrWhiteSpace(cleanCdxml)) return false;
            return TryBridgeLoadedIndigoToRdkit(
                indigo => TryLoadIndigoMoleculeOrReaction(indigo, cleanCdxml, out var rxnFlag) is { } loaded ? (loaded, rxnFlag) : (null, false),
                out rdkitInput, out rdkitFormat, out isReaction, out reactionSmiles, out hasIndigoQueryOrDummy, out fallbackSmiles);
        }

        if (MoleculeRenderer.IsKet(input))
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

        if (MoleculeRenderer.IsInchi(input))
        {
            rdkitInput = MoleculeRenderer.NormalizeInchi(input);
            rdkitFormat = NativeRdkit.FormatInchi;
            return true;
        }

        if (MoleculeRenderer.IsReactionSmiles(input) || MoleculeRenderer.IsRxnBlock(input))
        {
            try
            {
                using var lease = MoleculeRenderer.BorrowSession();
                var session = lease.Session;
                using var rxn = session.Indigo.loadReaction(input);
                if (MoleculeRenderer.CountReactionAtoms(rxn) > 0)
                {
                    isReaction = true;
                    try { reactionSmiles = rxn.smiles() ?? ""; } catch { reactionSmiles = ""; }
                    return !string.IsNullOrEmpty(reactionSmiles);
                }
            }
            catch { }
            return false;
        }

        if (MoleculeRenderer.IsSingleLineSmilesCandidate(input) && !MoleculeRenderer.HasValidSmilesBrackets(input))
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

    private static bool TryBridgeLoadedIndigoToRdkit(
        Func<Indigo, (IndigoObject? Obj, bool IsReaction)> loader,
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

        try
        {
            using var lease = MoleculeRenderer.BorrowSession();
            var session = lease.Session;
            var indigo = session.Indigo;
            var (obj, rxnFlag) = loader(indigo);
            if (obj == null) return false;
            using (obj)
            {
                if (rxnFlag)
                {
                    if (MoleculeRenderer.CountReactionAtoms(obj) <= 0) return false;
                    isReaction = true;
                    try { reactionSmiles = obj.smiles() ?? ""; } catch { reactionSmiles = ""; }
                    return !string.IsNullOrEmpty(reactionSmiles);
                }

                hasIndigoQueryOrDummy = IndigoIter.Any(obj.iterateAtoms(),
                    atom => atom.isPseudoatom() || atom.isRSite() || atom.isTemplateAtom());

                string? molBlock = null;
                try { indigo.setOption("molfile-saving-mode", "auto"); } catch { }
                try { molBlock = obj.molfile(); } catch { }
                if (hasIndigoQueryOrDummy || string.IsNullOrWhiteSpace(molBlock))
                {
                    try { fallbackSmiles = obj.canonicalSmiles() ?? obj.smiles(); }
                    catch { try { fallbackSmiles = obj.smiles(); } catch { } }
                }

                if (!string.IsNullOrWhiteSpace(molBlock))
                {
                    rdkitInput = molBlock!;
                    rdkitFormat = NativeRdkit.FormatMolBlock;
                    return true;
                }
                return hasIndigoQueryOrDummy;
            }
        }
        catch
        {
            return false;
        }
    }

    internal static string? TryComputeInchiViaIndigoFallback(string originalInput)
    {
        try
        {
            using var lease = MoleculeRenderer.BorrowSession();
            var session = lease.Session;
            using var mol = MoleculeRenderer.IsKet(originalInput)
                ? session.Indigo.loadMolecule(MoleculeRenderer.CleanKet(originalInput))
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
}
