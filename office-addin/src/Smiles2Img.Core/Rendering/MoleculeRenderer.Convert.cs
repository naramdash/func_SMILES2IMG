using System;
using System.Collections;
using System.Collections.Generic;
using System.Web.Script.Serialization;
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

        if (IsCdxml(input))
        {
            if (TryConvertCdxmlToKetAndSmiles(input, out var cdxmlKet, out var cdxmlSmiles))
            {
                ket = cdxmlKet;
                smiles = !string.IsNullOrWhiteSpace(embeddedSmiles) ? embeddedSmiles : (cdxmlSmiles ?? "");
                return true;
            }
            return false;
        }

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

        if (IsCdxml(trimmed))
        {
            return TryConvertCdxmlToKetAndSmiles(trimmed, out _, out var cdxmlSmiles) && !string.IsNullOrWhiteSpace(cdxmlSmiles)
                ? cdxmlSmiles
                : null;
        }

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

        if (IsCdxml(trimmed))
        {
            return TryConvertCdxmlToKetAndSmiles(trimmed, out var cdxmlKet, out _) && !string.IsNullOrWhiteSpace(cdxmlKet)
                ? cdxmlKet
                : null;
        }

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

        if (IsCdxml(trimmed))
        {
            if (!TryConvertCdxmlToKetAndSmiles(trimmed, out var cdxmlKet, out var cdxmlSmiles))
                return null;
            if (!string.IsNullOrWhiteSpace(cdxmlKet))
                return TryConvertToInchi(cdxmlKet);
            return !string.IsNullOrWhiteSpace(cdxmlSmiles) ? TryConvertToInchi(cdxmlSmiles) : null;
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

        if (IsCdxml(trimmed))
        {
            if (!TryConvertCdxmlToKetAndSmiles(trimmed, out var cdxmlKet, out var cdxmlSmiles))
                return null;
            if (!string.IsNullOrWhiteSpace(cdxmlKet))
                return TryConvertToInchiKey(cdxmlKet);
            return !string.IsNullOrWhiteSpace(cdxmlSmiles) ? TryConvertToInchiKey(cdxmlSmiles) : null;
        }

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

    /// <summary>
    /// Converts SMILES, InChI, reaction SMILES, or KET JSON into ChemDraw XML (CDXML) via EPAM Indigo.
    /// Automatically computes 2D coordinates when the input does not already contain layout geometry.
    /// </summary>
    public static string? TryConvertToCdxml(string? input)
    {
        if (string.IsNullOrWhiteSpace(input)) return null;
        var trimmed = StripStructurePrefixes(input, out _);
        if (string.IsNullOrWhiteSpace(trimmed)) return null;

        if (IsCdxml(trimmed))
            return CleanCdxml(trimmed);

        if (IsSingleLineSmilesCandidate(trimmed) && !HasValidSmilesBrackets(trimmed))
            return null;

        try
        {
            var session = GetSession();
            IndigoObject? obj = null;
            var isReaction = false;

            if (IsKet(trimmed))
            {
                var cleanKet = CleanKet(trimmed);
                try { obj = session.Indigo.loadMolecule(cleanKet); }
                catch
                {
                    try { obj = session.Indigo.loadReaction(cleanKet); isReaction = true; } catch { }
                }
            }
            else if (IsInchi(trimmed))
            {
                obj = session.Inchi.loadMolecule(NormalizeInchi(trimmed));
            }
            else if (IsReactionSmiles(trimmed))
            {
                obj = ParseReaction(session.Indigo, trimmed, out _);
                isReaction = true;
            }
            else
            {
                try { obj = session.Indigo.loadMolecule(trimmed); }
                catch
                {
                    try { obj = session.Indigo.loadReaction(trimmed); isReaction = true; } catch { }
                }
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

                    var cdxml = obj.cdxml();
                    if (!string.IsNullOrWhiteSpace(cdxml) && cdxml.IndexOf("<CDXML", StringComparison.OrdinalIgnoreCase) >= 0)
                        return cdxml;
                }
            }
        }
        catch { }

        return null;
    }

    /// <summary>
    /// Parses a ChemDraw XML (CDXML) molecule or reaction via EPAM Indigo into compact KET JSON
    /// (preserving 2D coordinates and reaction arrows) and canonical SMILES (via RDKit when single-molecule).
    /// </summary>
    public static bool TryConvertCdxmlToKetAndSmiles(string? cdxmlInput, out string? ket, out string? smiles)
    {
        ket = null;
        smiles = null;
        if (!IsCdxml(cdxmlInput)) return false;

        var cleanCdxml = CleanCdxml(cdxmlInput);
        if (string.IsNullOrWhiteSpace(cleanCdxml)) return false;

        try
        {
            var session = GetSession();
            IndigoObject? obj = null;
            bool isReaction = false;

            try
            {
                obj = session.Indigo.loadMolecule(cleanCdxml);
                if (obj.countAtoms() <= 0)
                {
                    obj.Dispose();
                    obj = null;
                }
            }
            catch
            {
                obj?.Dispose();
                obj = null;
            }

            if (obj == null)
            {
                try
                {
                    obj = session.Indigo.loadReaction(cleanCdxml);
                    isReaction = true;
                    if (obj.countMolecules() <= 0)
                    {
                        obj.Dispose();
                        obj = null;
                    }
                }
                catch
                {
                    obj?.Dispose();
                    obj = null;
                }
            }

            if (obj == null) return false;

            using (obj)
            {
                try
                {
                    var rawKet = obj.json();
                    if (!string.IsNullOrWhiteSpace(rawKet))
                        ket = StructureMetadata.CompactKet(rawKet);
                }
                catch { }

                if (isReaction)
                {
                    try { smiles = obj.smiles()?.Trim(); } catch { }
                }
                else
                {
                    try
                    {
                        var molBlock = obj.molfile();
                        if (!string.IsNullOrWhiteSpace(molBlock))
                            smiles = NativeRdkit.TryToSmiles(molBlock, NativeRdkit.FormatMolBlock);
                    }
                    catch { }

                    if (string.IsNullOrWhiteSpace(smiles))
                    {
                        try { smiles = obj.smiles()?.Trim(); } catch { }
                    }
                }

                return !string.IsNullOrWhiteSpace(ket) || !string.IsNullOrWhiteSpace(smiles);
            }
        }
        catch
        {
            return false;
        }
    }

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
        if (string.IsNullOrWhiteSpace(ketJson) || !IsKet(ketJson))
            return false;

        try
        {
            var serializer = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
            if (serializer.DeserializeObject(CleanKet(ketJson)) is not Dictionary<string, object> doc)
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
    /// Strictly validates structure data destined for an Excel SMILES2IMG or INCHI2IMG cell formula.
    /// Rejects non-SMILES canvas elements (text, shapes, multi-step arrows, polymer brackets, query features)
    /// and structures that cannot be converted cleanly to SMILES (or IUPAC InChI when <paramref name="requireInchi"/> is true).
    /// </summary>
    public static bool TryValidateExcelFormulaStructure(
        string? smiles,
        string? ket,
        bool requireInchi,
        out string? validatedData,
        out string? warningMessage)
    {
        validatedData = null;
        warningMessage = null;

        if (HasNonSmilesKetFeatures(ket, out var nonSmilesReason))
        {
            warningMessage =
                $"Excel cell formulas only support structures convertible to SMILES (single molecules and simple '>>' reactions).\n\n" +
                $"Blocked because the structure contains {nonSmilesReason}, which cannot be stored in a SMILES formula.\n\n" +
                "Remove unsupported canvas elements to insert into Excel, or use Word / PowerPoint for rich reaction diagrams.";
            return false;
        }

        var trimmedSmiles = smiles?.Trim() ?? "";
        if (string.IsNullOrWhiteSpace(trimmedSmiles) || !IsStrictSmilesFormulaInput(trimmedSmiles))
        {
            warningMessage =
                "This structure cannot be converted to a valid SMILES string for Excel.\n\n" +
                "Please edit the drawing into a SMILES-compatible molecule or simple '>>' reaction, or use Word / PowerPoint for complex canvases.";
            return false;
        }

        if (IsReactionSmiles(trimmedSmiles))
        {
            if (requireInchi)
            {
                warningMessage =
                    "InChI formulas (=INCHI2IMG) only support single molecules, not chemical reactions ('>>').\n\n" +
                    "Edit the structure into a single molecule, or use Insert / Edit (SMILES) for reactions.";
                return false;
            }

            try
            {
                var session = GetSession();
                using var rxn = ParseReaction(session.Indigo, trimmedSmiles, out _);
                validatedData = trimmedSmiles;
                return true;
            }
            catch
            {
                warningMessage =
                    "This reaction cannot be represented as a valid reaction SMILES ('>>') for Excel.\n\n" +
                    "Please simplify the reaction or use Word / PowerPoint for multi-step reaction diagrams.";
                return false;
            }
        }

        if (!NativeRdkit.Validate(trimmedSmiles, NativeRdkit.FormatSmiles))
        {
            warningMessage =
                "The drawn structure could not be validated as a standard SMILES string.\n\n" +
                "Please check atom valences or remove non-SMILES query features before applying to Excel.";
            return false;
        }

        if (requireInchi)
        {
            var inchi = TryConvertToInchi(trimmedSmiles);
            if (string.IsNullOrWhiteSpace(inchi))
            {
                warningMessage =
                    "This structure cannot be converted to a standard IUPAC InChI string.\n\n" +
                    "Edit the structure into a standard single molecule, or use Insert / Edit (SMILES).";
                return false;
            }
            validatedData = inchi;
            return true;
        }

        validatedData = trimmedSmiles;
        return true;
    }
}
