using System;
using System.Collections;
using System.Collections.Generic;
using Smiles2Img.Common;

namespace Smiles2Img.Rendering;

/// <summary>
/// Ketcher KET JSON inspection and strict Excel formula validation (rejecting non-SMILES canvas elements).
/// </summary>
public static partial class StructureConverter
{
    private static readonly HashSet<string> AllowedSmilesReactionArrowModes = new(StringComparer.OrdinalIgnoreCase)
    {
        "open-angle",
        "filled-triangle",
        "filled-bow"
    };

    private static readonly HashSet<string> NonSmilesSGroupTypes = new(StringComparer.OrdinalIgnoreCase)
    {
        "SRU",
        "MUL",
        "GEN",
        "DAT"
    };

    /// <summary>
    /// Inspects a Ketcher KET JSON payload for diagram elements that cannot be represented losslessly
    /// in SMILES (text annotations, reaction conditions, shapes, images, multi-step/non-standard arrows,
    /// polymer/bracket S-groups, R-group definitions, query bonds/atom lists, or macromolecule monomers).
    /// </summary>
    public static bool HasNonSmilesKetFeatures(string? ketJson, out string? reason)
    {
        reason = null;
        if (string.IsNullOrWhiteSpace(ketJson) || !MoleculeRenderer.IsKet(ketJson))
            return false;

        try
        {
            if (JsonHelper.DeserializeObject(MoleculeRenderer.CleanKet(ketJson)) is not Dictionary<string, object> doc)
                return false;

            int arrowCount = 0;

            bool InspectNodeType(Dictionary<string, object> obj, out string? nodeReason)
            {
                nodeReason = null;
                var type = obj.TryGetValue("type", out var tObj) ? tObj as string : null;
                if (string.IsNullOrWhiteSpace(type)) return false;

                switch (type!.ToLowerInvariant())
                {
                    case "text":
                        nodeReason = "text labels or reaction condition annotations";
                        return true;
                    case "simpleobject":
                        nodeReason = "drawn shapes or graphic lines";
                        return true;
                    case "image":
                        nodeReason = "embedded canvas images";
                        return true;
                    case "multitailarrow":
                        nodeReason = "multi-tail reaction arrows";
                        return true;
                    case "rgroup":
                    case "rlogic":
                    case "rglabel":
                        nodeReason = "R-group definitions";
                        return true;
                    case "monomer":
                    case "ambiguousmonomer":
                    case "monomertemplate":
                    case "peptide":
                    case "rna":
                    case "chem":
                        nodeReason = "macromolecule monomers";
                        return true;
                    case "arrow":
                        arrowCount++;
                        if (arrowCount > 1)
                        {
                            nodeReason = "multi-step or multiple reaction arrows";
                            return true;
                        }
                        if (obj.TryGetValue("data", out var dataObj) && dataObj is Dictionary<string, object> arrowData &&
                            arrowData.TryGetValue("mode", out var modeObj) && modeObj is string mode &&
                            !string.IsNullOrWhiteSpace(mode) &&
                            !AllowedSmilesReactionArrowModes.Contains(mode))
                        {
                            nodeReason = $"non-standard reaction arrow ({mode})";
                            return true;
                        }
                        return false;
                    case "molecule":
                        if (obj.TryGetValue("atoms", out var atomsObj) && atomsObj is IEnumerable atoms)
                        {
                            foreach (var a in atoms)
                            {
                                if (a is not Dictionary<string, object> atom) continue;
                                var atomType = atom.TryGetValue("type", out var atObj) ? atObj as string : null;
                                if (string.Equals(atomType, "atom-list", StringComparison.OrdinalIgnoreCase) ||
                                    string.Equals(atomType, "rg-label", StringComparison.OrdinalIgnoreCase) ||
                                    atom.ContainsKey("rglabel") ||
                                    atom.ContainsKey("queryProperties") ||
                                    atom.ContainsKey("substitutionCount") ||
                                    atom.ContainsKey("unsaturatedAtom") ||
                                    atom.ContainsKey("ringBondCount"))
                                {
                                    nodeReason = "query atoms or R-group labels";
                                    return true;
                                }
                            }
                        }
                        if (obj.TryGetValue("bonds", out var bondsObj) && bondsObj is IEnumerable bonds)
                        {
                            foreach (var b in bonds)
                            {
                                if (b is not Dictionary<string, object> bond) continue;
                                if (bond.TryGetValue("type", out var btObj) && btObj is int bt && bt is >= 5 and <= 8)
                                {
                                    nodeReason = "query bonds";
                                    return true;
                                }
                            }
                        }
                        if (obj.TryGetValue("sgroups", out var sgObj) && sgObj is IEnumerable sgroups)
                        {
                            foreach (var sg in sgroups)
                            {
                                if (sg is not Dictionary<string, object> sgroup) continue;
                                var sgType = sgroup.TryGetValue("type", out var stObj) ? stObj as string : null;
                                if (!string.IsNullOrWhiteSpace(sgType) && NonSmilesSGroupTypes.Contains(sgType!))
                                {
                                    nodeReason = $"polymer or bracket S-group ({sgType})";
                                    return true;
                                }
                            }
                        }
                        return false;
                }
                return false;
            }

            if (doc.TryGetValue("root", out var rootObj) && rootObj is Dictionary<string, object> root &&
                root.TryGetValue("nodes", out var nodesObj) && nodesObj is IEnumerable nodes)
            {
                foreach (var n in nodes)
                {
                    if (n is Dictionary<string, object> nodeDict && InspectNodeType(nodeDict, out reason))
                        return true;
                }
            }

            foreach (var kv in doc)
            {
                if (string.Equals(kv.Key, "root", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(kv.Key, "header", StringComparison.OrdinalIgnoreCase))
                    continue;
                if (kv.Value is Dictionary<string, object> entryDict && InspectNodeType(entryDict, out reason))
                    return true;
            }
        }
        catch { }

        return false;
    }

    /// <summary>
    /// Returns true if the supplied Ketcher KET JSON contains at least one canvas node
    /// (molecule, reaction arrow, text annotation, shape, etc.) rather than an empty canvas.
    /// </summary>
    public static bool HasRenderableKetContent(string? ket)
    {
        if (string.IsNullOrWhiteSpace(ket) || !MoleculeRenderer.IsKet(ket))
            return false;

        try
        {
            var cleanKet = MoleculeRenderer.CleanKet(ket);
            if (JsonHelper.DeserializeObject(cleanKet) is not Dictionary<string, object> doc)
                return false;

            if (doc.TryGetValue("root", out var rootObj) && rootObj is Dictionary<string, object> root &&
                root.TryGetValue("nodes", out var nodesObj) && nodesObj is IEnumerable nodes)
            {
                foreach (var _ in nodes)
                    return true;
            }

            foreach (var kv in doc)
            {
                if (string.Equals(kv.Key, "root", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(kv.Key, "header", StringComparison.OrdinalIgnoreCase))
                    continue;
                if (kv.Value is Dictionary<string, object>)
                    return true;
            }
        }
        catch { }

        return false;
    }

    /// <summary>
    /// Strictly validates structure data destined for an Excel SMILES2IMG cell formula.
    /// Rejects non-SMILES canvas elements (text, shapes, multi-step arrows, polymer brackets, query features)
    /// and structures that cannot be converted cleanly to SMILES or single-arrow reaction SMILES.
    /// </summary>
    public static bool TryValidateExcelFormulaStructure(
        string? smiles,
        string? ket,
        out string? validatedData,
        out string? warningMessage)
    {
        validatedData = null;
        warningMessage = null;

        if (HasNonSmilesKetFeatures(ket, out var nonSmilesReason))
        {
            warningMessage =
                $"Excel cell formulas only support structures convertible to SMILES (single molecules and simple '>>' reactions).\n\n" +
                $"This drawing contains {nonSmilesReason}, which cannot be stored in a SMILES cell formula.";
            return false;
        }

        var trimmedSmiles = smiles?.Trim() ?? "";
        if (string.IsNullOrWhiteSpace(trimmedSmiles) || !MoleculeRenderer.IsStrictSmilesFormulaInput(trimmedSmiles))
        {
            warningMessage =
                "This structure cannot be converted to a valid SMILES string for an Excel cell formula.";
            return false;
        }

        if (MoleculeRenderer.IsReactionSmiles(trimmedSmiles))
        {
            try
            {
                using var lease = MoleculeRenderer.BorrowSession();
                var session = lease.Session;
                using var rxn = MoleculeRenderer.ParseReaction(session.Indigo, trimmedSmiles, out _);
                validatedData = trimmedSmiles;
                return true;
            }
            catch
            {
                warningMessage =
                    "This reaction cannot be represented as a single-arrow reaction SMILES ('>>') for an Excel cell formula.";
                return false;
            }
        }

        if (!NativeRdkit.Validate(trimmedSmiles, NativeRdkit.FormatSmiles))
        {
            warningMessage =
                "The drawn structure could not be validated as a standard SMILES string for an Excel cell formula.";
            return false;
        }

        validatedData = trimmedSmiles;
        return true;
    }
}
