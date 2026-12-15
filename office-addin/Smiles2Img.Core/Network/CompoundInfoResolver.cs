using Smiles2Img.Rendering;

namespace Smiles2Img.Network;

/// <summary>
/// Composes pure offline RDKit physicochemical descriptors (<see cref="MoleculePropertyCalculator"/>)
/// with name and CAS enrichment from the built-in offline catalog, local 30-day disk cache,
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
        var info = MoleculePropertyCalculator.TryGetMoleculeInfo(structureOrSmiles);
        if (info == null || !resolvePubChem || !info.CanHaveCasNumber)
            return info;
        var (name, iupac) = PubChemResolver.ResolveCompound(info.Smiles, documentKey: NetworkPolicyManager.ActiveDocumentKey);
        return string.IsNullOrWhiteSpace(name) && string.IsNullOrWhiteSpace(iupac)
            ? info
            : MoleculePropertyCalculator.CloneWithNames(info, name, iupac);
    }

    /// <summary>
    /// Enriches a descriptor without mutating the calculator cache. Local identifiers are
    /// available even when the document disallows online lookup.
    /// </summary>
    internal static MoleculeInfo AttachIdentifiers(MoleculeInfo info, bool resolvePubChem = false, string? documentKey = null)
    {
        if (!info.CanHaveCasNumber)
            return info;

        var (name, iupac) = string.IsNullOrWhiteSpace(info.SubstanceName)
            ? resolvePubChem
                ? PubChemResolver.ResolveCompound(info.Smiles, documentKey: documentKey)
                : PubChemResolver.ResolveCompoundOffline(info.Smiles)
            : (info.CompoundName, info.IupacName);
        var cas = string.IsNullOrWhiteSpace(info.CasNumber)
            ? resolvePubChem
                ? PubChemResolver.ResolveSmilesToCas(info.Smiles, documentKey: documentKey)
                : PubChemResolver.ResolveSmilesToCasOffline(info.Smiles)
            : info.CasNumber;

        if (name == info.CompoundName && iupac == info.IupacName && string.IsNullOrWhiteSpace(cas))
            return info;

        var result = info.Clone();
        result.CompoundName = name;
        result.IupacName = iupac;
        result.CasNumber = cas ?? "";
        return result;
    }

    public static MoleculeInfo AttachLocalCompoundName(MoleculeInfo info) => info == null ? info! : AttachIdentifiers(info);
}
