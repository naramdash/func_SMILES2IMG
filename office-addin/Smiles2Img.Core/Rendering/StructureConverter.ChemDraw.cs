using System;
using com.epam.indigo;

namespace Smiles2Img.Rendering;

/// <summary>
/// ChemDraw (CDX / CDXML) and MDL Molfile / RXN bidirectional conversion helpers via EPAM Indigo.
/// </summary>
public static partial class StructureConverter
{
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
        => TryLoadIndigoObject(() => indigo.loadMolecule(data), () => indigo.loadReaction(data), out isReaction);

    private static IndigoObject? TryLoadIndigoMoleculeOrReaction(Indigo indigo, byte[] data, out bool isReaction)
        => TryLoadIndigoObject(() => indigo.loadMolecule(data), () => indigo.loadReaction(data), out isReaction);

    private static IndigoObject? TryLoadIndigoObject(
        Func<IndigoObject> loadMolecule,
        Func<IndigoObject> loadReaction,
        out bool isReaction)
    {
        isReaction = false;
        IndigoObject? obj = null;
        try
        {
            obj = loadMolecule();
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
                obj = loadReaction();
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
            using var lease = MoleculeRenderer.BorrowSession();
            var session = lease.Session;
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
            using var lease = MoleculeRenderer.BorrowSession();
            var session = lease.Session;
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
            using var lease = MoleculeRenderer.BorrowSession();
            var session = lease.Session;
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
            using var lease = MoleculeRenderer.BorrowSession();
            var session = lease.Session;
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
            using var lease = MoleculeRenderer.BorrowSession();
            var session = lease.Session;
            using var obj = TryLoadIndigoMoleculeOrReaction(session.Indigo, cleanCdxml, out bool isReaction);
            if (obj == null) return false;
            return TryExtractKetAndSmilesFromLoadedObject(obj, isReaction, out ket, out smiles);
        }
        catch
        {
            return false;
        }
    }
}
