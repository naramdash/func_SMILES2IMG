using System;
using Smiles2Img.Rendering;

namespace Smiles2Img.Network;

/// <summary>
/// Composes pure offline RDKit physicochemical descriptors (<see cref="MoleculePropertyCalculator"/>)
/// with compound/IUPAC name enrichment from the built-in offline catalog, local 30-day disk cache,
/// or opt-in PubChem lookup (<see cref="PubChemResolver"/>).
/// </summary>
public static class CompoundInfoResolver
{
    /// <summary>
    /// Computes RDKit descriptors via <see cref="MoleculePropertyCalculator.TryGetMoleculeInfo"/> and,
    /// when <paramref name="resolvePubChem"/> is true, layers compound/IUPAC names from
    /// <see cref="PubChemResolver.ResolveCompound"/> onto a cloned <see cref="MoleculeInfo"/> without
    /// mutating the offline descriptor LRU cache.
    /// </summary>
    public static MoleculeInfo? TryGetMoleculeInfo(string? structureOrSmiles, bool resolvePubChem = false)
    {
        var offlineInfo = MoleculePropertyCalculator.TryGetMoleculeInfo(structureOrSmiles);
        if (offlineInfo == null)
            return null;

        if (!resolvePubChem || offlineInfo.IsReaction || offlineInfo.HasQueryOrDummyAtoms || string.IsNullOrWhiteSpace(offlineInfo.Smiles))
            return offlineInfo;

        var resolved = PubChemResolver.ResolveCompound(offlineInfo.Smiles);
        if (string.IsNullOrEmpty(resolved.CompoundName) && string.IsNullOrEmpty(resolved.IupacName))
            return offlineInfo;

        return MoleculePropertyCalculator.CloneWithNames(offlineInfo, resolved.CompoundName, resolved.IupacName);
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

        return MoleculePropertyCalculator.CloneWithNames(info, resolved.CompoundName, resolved.IupacName);
    }
}
