using System;
using System.Collections;
using System.Collections.Generic;
using System.Web.Script.Serialization;
using com.epam.indigo;

namespace Smiles2Img.Rendering;

/// <summary>
/// Format conversion, cross-engine bridging (KET/CDXML via Indigo -> MolBlock -> RDKit),
/// and strict Excel formula validation (rejecting non-SMILES KET canvas elements).
/// </summary>
public static class StructureConverter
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
                var session = MoleculeRenderer.GetSession();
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
    /// Computes RDKit's canonical aromatized isomeric SMILES without calculating full descriptors or InChI.
    /// Used to index OfflineCompoundCatalog reverse lookup keys.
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
            var session = MoleculeRenderer.GetSession();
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

        if (MoleculeRenderer.IsSingleLineSmilesCandidate(trimmed) && !MoleculeRenderer.HasValidSmilesBrackets(trimmed))
            return null;

        var directKey = NativeRdkit.TryToInchiKey(trimmed, NativeRdkit.FormatSmiles);
        if (!string.IsNullOrEmpty(directKey))
            return directKey;

        var inchiStr = TryConvertToInchi(trimmed);
        return !string.IsNullOrEmpty(inchiStr) ? NativeRdkit.TryInchiToInchiKey(inchiStr!) : null;
    }

    private static IndigoObject? TryLoadIndigoObjectForExport(
        MoleculeRenderer.IndigoSession session,
        string trimmed,
        out bool isReaction)
    {
        isReaction = false;
        IndigoObject? obj = null;

        if (MoleculeRenderer.TryDecodeCdxBase64(trimmed, out var cdxBytes) && cdxBytes != null)
        {
            obj = TryLoadIndigoMoleculeOrReaction(session.Indigo, cdxBytes, out isReaction);
        }
        else if (MoleculeRenderer.IsCdxml(trimmed))
        {
            var cleanCdxml = MoleculeRenderer.CleanCdxml(trimmed);
            obj = TryLoadIndigoMoleculeOrReaction(session.Indigo, cleanCdxml, out isReaction);
        }
        else if (MoleculeRenderer.IsKet(trimmed))
        {
            var cleanKet = MoleculeRenderer.CleanKet(trimmed);
            try { obj = session.Indigo.loadMolecule(cleanKet); }
            catch
            {
                try { obj = session.Indigo.loadReaction(cleanKet); isReaction = true; } catch { }
            }
        }
        else if (MoleculeRenderer.IsInchi(trimmed))
        {
            obj = session.Inchi.loadMolecule(MoleculeRenderer.NormalizeInchi(trimmed));
        }
        else if (MoleculeRenderer.IsReactionSmiles(trimmed))
        {
            obj = MoleculeRenderer.ParseReaction(session.Indigo, trimmed, out _);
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

        if (obj != null && !isReaction && MoleculeRenderer.GetBadValenceError(obj) != null)
        {
            obj.Dispose();
            return null;
        }

        return obj;
    }

    private static IndigoObject? TryLoadIndigoMoleculeOrReaction(Indigo indigo, string data, out bool isReaction)
    {
        isReaction = false;
        IndigoObject? obj = null;
        try
        {
            obj = indigo.loadMolecule(data);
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
                obj = indigo.loadReaction(data);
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

        return obj;
    }

    private static IndigoObject? TryLoadIndigoMoleculeOrReaction(Indigo indigo, byte[] data, out bool isReaction)
    {
        isReaction = false;
        IndigoObject? obj = null;
        try
        {
            obj = indigo.loadMolecule(data);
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
                obj = indigo.loadReaction(data);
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

        return obj;
    }

    private static bool TryExtractKetAndSmilesFromLoadedObject(
        IndigoObject obj,
        bool isReaction,
        out string? ket,
        out string? smiles)
    {
        ket = null;
        smiles = null;

        try
        {
            var rawKet = obj.json();
            if (!string.IsNullOrWhiteSpace(rawKet))
                ket = CompactKet(rawKet);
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

    /// <summary>
    /// Converts SMILES, InChI, reaction SMILES, KET JSON, CDXML, or binary CDX into native ChemDraw
    /// payloads simultaneously: binary CDX (VjCD0100), ChemDraw XML (CDXML), and optional Windows MDLCT bytes.
    /// Automatically applies Kekule + horizontal 2D layout when the input lacks 2D coordinates.
    /// </summary>
    public static bool TryConvertToChemDrawPayloads(
        string? input,
        out byte[]? cdxBytes,
        out string? cdxml,
        out byte[]? mdlctBytes)
    {
        cdxBytes = null;
        cdxml = null;
        mdlctBytes = null;

        if (string.IsNullOrWhiteSpace(input)) return false;
        var trimmed = MoleculeRenderer.StripStructurePrefixes(input, out _);
        if (string.IsNullOrWhiteSpace(trimmed)) return false;

        if (MoleculeRenderer.HasCdxPrefix(trimmed) && !MoleculeRenderer.IsCdxBase64(trimmed))
            return false;

        if (MoleculeRenderer.IsSingleLineSmilesCandidate(trimmed) && !MoleculeRenderer.HasValidSmilesBrackets(trimmed))
            return false;

        byte[]? inputCdxBytes = null;
        if (MoleculeRenderer.TryDecodeCdxBase64(trimmed, out var decodedCdx))
            inputCdxBytes = decodedCdx;

        string? inputCdxmlFallback = MoleculeRenderer.IsCdxml(trimmed) ? MoleculeRenderer.CleanCdxml(trimmed) : null;

        try
        {
            var session = MoleculeRenderer.GetSession();
            using var obj = TryLoadIndigoObjectForExport(session, trimmed, out _);
            if (obj != null)
            {
                EnsureHorizontalKekuleLayoutIfNeeded(session.Indigo, obj);

                try
                {
                    var rawCdxml = obj.cdxml();
                    if (!string.IsNullOrWhiteSpace(rawCdxml) && rawCdxml.IndexOf("<CDXML", StringComparison.OrdinalIgnoreCase) >= 0)
                        cdxml = rawCdxml;
                }
                catch { }

                if (inputCdxBytes != null)
                {
                    cdxBytes = inputCdxBytes;
                }
                else
                {
                    try
                    {
                        var b64 = obj.b64cdx();
                        if (!string.IsNullOrWhiteSpace(b64))
                        {
                            var rawCdx = Convert.FromBase64String(b64);
                            if (MoleculeRenderer.HasCdxMagicHeader(rawCdx))
                                cdxBytes = rawCdx;
                        }
                    }
                    catch { }
                }

                try
                {
                    var rawMdlct = obj.mdlct();
                    if (rawMdlct != null && rawMdlct.Length > 0)
                        mdlctBytes = rawMdlct;
                }
                catch { }
            }
        }
        catch { }

        if (string.IsNullOrWhiteSpace(cdxml) && !string.IsNullOrWhiteSpace(inputCdxmlFallback))
            cdxml = inputCdxmlFallback;

        if (cdxBytes == null && inputCdxBytes != null)
            cdxBytes = inputCdxBytes;

        return !string.IsNullOrWhiteSpace(cdxml) || cdxBytes != null;
    }

    /// <summary>
    /// Converts SMILES, InChI, reaction SMILES, KET JSON, or binary CDX into ChemDraw XML (CDXML) via EPAM Indigo.
    /// Automatically computes 2D coordinates when the input does not already contain layout geometry.
    /// </summary>
    public static string? TryConvertToCdxml(string? input)
    {
        if (string.IsNullOrWhiteSpace(input)) return null;
        var trimmed = MoleculeRenderer.StripStructurePrefixes(input, out _);
        if (string.IsNullOrWhiteSpace(trimmed)) return null;

        if (MoleculeRenderer.IsCdxml(trimmed))
            return MoleculeRenderer.CleanCdxml(trimmed);

        if (MoleculeRenderer.HasCdxPrefix(trimmed) && !MoleculeRenderer.IsCdxBase64(trimmed))
            return null;

        if (MoleculeRenderer.IsSingleLineSmilesCandidate(trimmed) && !MoleculeRenderer.HasValidSmilesBrackets(trimmed))
            return null;

        try
        {
            var session = MoleculeRenderer.GetSession();
            using var obj = TryLoadIndigoObjectForExport(session, trimmed, out _);
            if (obj != null)
            {
                EnsureHorizontalKekuleLayoutIfNeeded(session.Indigo, obj);

                var cdxml = obj.cdxml();
                if (!string.IsNullOrWhiteSpace(cdxml) && cdxml.IndexOf("<CDXML", StringComparison.OrdinalIgnoreCase) >= 0)
                    return cdxml;
            }
        }
        catch { }

        return null;
    }

    /// <summary>
    /// Parses a binary ChemDraw CDX buffer (magic header VjCD0100) via EPAM Indigo into compact KET JSON
    /// (preserving 2D coordinates and reaction arrows) and canonical SMILES (via RDKit when single-molecule).
    /// </summary>
    public static bool TryConvertCdxBytesToKetAndSmiles(byte[]? cdxBytes, out string? ket, out string? smiles)
    {
        ket = null;
        smiles = null;
        if (!MoleculeRenderer.HasCdxMagicHeader(cdxBytes)) return false;

        try
        {
            var session = MoleculeRenderer.GetSession();
            using var obj = TryLoadIndigoMoleculeOrReaction(session.Indigo, cdxBytes!, out bool isReaction);
            if (obj == null) return false;
            return TryExtractKetAndSmilesFromLoadedObject(obj, isReaction, out ket, out smiles);
        }
        catch
        {
            return false;
        }
    }

    /// <summary>
    /// Parses a base64-wrapped binary ChemDraw CDX payload ("CDX:&lt;base64&gt;") into compact KET JSON
    /// and canonical SMILES.
    /// </summary>
    public static bool TryConvertCdxBase64ToKetAndSmiles(string? cdxInput, out string? ket, out string? smiles)
    {
        ket = null;
        smiles = null;
        if (!MoleculeRenderer.TryDecodeCdxBase64(cdxInput, out var cdxBytes) || cdxBytes == null)
            return false;

        return TryConvertCdxBytesToKetAndSmiles(cdxBytes, out ket, out smiles);
    }

    /// <summary>
    /// Parses an MDL Molfile or RXN block (e.g. decoded from Windows clipboard MDLCT) via EPAM Indigo
    /// into compact KET JSON (preserving 2D coordinates) and canonical SMILES.
    /// </summary>
    public static bool TryConvertMolBlockToKetAndSmiles(string? molInput, out string? ket, out string? smiles)
    {
        ket = null;
        smiles = null;
        if (!MoleculeRenderer.IsMolBlock(molInput)) return false;

        try
        {
            var session = MoleculeRenderer.GetSession();
            using var obj = TryLoadIndigoMoleculeOrReaction(session.Indigo, molInput!, out bool isReaction);
            if (obj == null) return false;
            return TryExtractKetAndSmilesFromLoadedObject(obj, isReaction, out ket, out smiles);
        }
        catch
        {
            return false;
        }
    }

    /// <summary>
    /// Parses a ChemDraw XML (CDXML) molecule or reaction via EPAM Indigo into compact KET JSON
    /// (preserving 2D coordinates and reaction arrows) and canonical SMILES (via RDKit when single-molecule).
    /// </summary>
    public static bool TryConvertCdxmlToKetAndSmiles(string? cdxmlInput, out string? ket, out string? smiles)
    {
        ket = null;
        smiles = null;
        if (!MoleculeRenderer.IsCdxml(cdxmlInput)) return false;

        var cleanCdxml = MoleculeRenderer.CleanCdxml(cdxmlInput);
        if (string.IsNullOrWhiteSpace(cleanCdxml)) return false;

        try
        {
            var session = MoleculeRenderer.GetSession();
            using var obj = TryLoadIndigoMoleculeOrReaction(session.Indigo, cleanCdxml, out bool isReaction);
            if (obj == null) return false;
            return TryExtractKetAndSmilesFromLoadedObject(obj, isReaction, out ket, out smiles);
        }
        catch
        {
            return false;
        }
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

        var cleanKet = MoleculeRenderer.CleanKet(ketInput);
        if (string.IsNullOrWhiteSpace(cleanKet)) return false;

        try
        {
            var session = MoleculeRenderer.GetSession();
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

        if (MoleculeRenderer.HasCdxPrefix(input))
        {
            if (!TryConvertCdxBase64ToKetAndSmiles(input, out var cdxKet, out var cdxSmiles))
                return false;
            var bridged = !string.IsNullOrWhiteSpace(cdxKet) ? cdxKet! : (cdxSmiles ?? "");
            if (string.IsNullOrWhiteSpace(bridged))
                return false;
            return TryPrepareRdkitInput(bridged, out rdkitInput, out rdkitFormat, out isReaction, out reactionSmiles, out hasIndigoQueryOrDummy, out fallbackSmiles);
        }

        if (MoleculeRenderer.IsCdxml(input))
        {
            if (!TryConvertCdxmlToKetAndSmiles(input, out var cdxmlKet, out var cdxmlSmiles))
                return false;
            var bridged = !string.IsNullOrWhiteSpace(cdxmlKet) ? cdxmlKet! : (cdxmlSmiles ?? "");
            if (string.IsNullOrWhiteSpace(bridged))
                return false;
            return TryPrepareRdkitInput(bridged, out rdkitInput, out rdkitFormat, out isReaction, out reactionSmiles, out hasIndigoQueryOrDummy, out fallbackSmiles);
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

        if (MoleculeRenderer.IsReactionSmiles(input))
        {
            try
            {
                var session = MoleculeRenderer.GetSession();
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

    internal static string? TryComputeInchiViaIndigoFallback(string originalInput)
    {
        try
        {
            var session = MoleculeRenderer.GetSession();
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
            var serializer = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
            if (serializer.DeserializeObject(MoleculeRenderer.CleanKet(ketJson)) is not Dictionary<string, object> doc)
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
            var serializer = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
            if (serializer.DeserializeObject(ket!) is not Dictionary<string, object> doc)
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
                var session = MoleculeRenderer.GetSession();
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
            var serializer = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
            var obj = serializer.DeserializeObject(ket!);
            return serializer.Serialize(obj);
        }
        catch
        {
            return ket!.Trim();
        }
    }
}
