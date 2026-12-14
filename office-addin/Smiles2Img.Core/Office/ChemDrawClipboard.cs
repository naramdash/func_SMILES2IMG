using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Windows.Forms;
using Smiles2Img.Rendering;

namespace Smiles2Img.Office;

/// <summary>
/// Native ChemDraw clipboard format integration (binary CDX, UTF-8 CDXML, and Windows MDLCT)
/// for copy-to-ChemDraw and paste-from-ChemDraw workflows across Office hosts.
/// </summary>
public static partial class SafeClipboard
{
    public const string FormatChemDrawInterchange = "ChemDraw Interchange Format";
    public const string FormatChemDrawXml = "ChemDraw XML";
    public const string FormatMimeCdxml = "chemical/x-cdxml";
    public const string FormatMdlct = "MDLCT";
    public const string FormatMdlCtUnderscore = "MDL_CT";

    private static readonly uint CfChemDrawInterchange = RegisterClipboardFormat(FormatChemDrawInterchange);
    private static readonly uint CfChemDrawXml = RegisterClipboardFormat(FormatChemDrawXml);
    private static readonly uint CfMimeCdxml = RegisterClipboardFormat(FormatMimeCdxml);
    private static readonly uint CfMdlct = RegisterClipboardFormat(FormatMdlct);
    private static readonly uint CfMdlCtUnderscore = RegisterClipboardFormat(FormatMdlCtUnderscore);

    /// <summary>
    /// Registers native ChemDraw clipboard formats in a single Win32 clipboard transaction:
    /// binary CDX ("ChemDraw Interchange Format"), UTF-8 CDXML ("ChemDraw XML" + "chemical/x-cdxml"),
    /// optional Windows "MDLCT", and CF_UNICODETEXT (CDXML text fallback for editors/scripts).
    /// Enables direct Ctrl+V pasting of editable chemical structures into ChemDraw Desktop.
    /// </summary>
    public static bool SetChemDrawFormats(
        byte[]? cdxBytes,
        string? cdxmlText,
        byte[]? mdlctBytes = null,
        int maxRetries = 4,
        int delayMs = 20)
    {
        bool hasValidCdx = MoleculeRenderer.HasCdxMagicHeader(cdxBytes);
        bool hasCdxml = !string.IsNullOrWhiteSpace(cdxmlText);
        if (!hasValidCdx && !hasCdxml)
            return false;

        byte[]? cdxmlUtf8 = hasCdxml ? Encoding.UTF8.GetBytes(cdxmlText!) : null;
        byte[]? unicodeBytes = null;
        if (hasCdxml)
        {
            unicodeBytes = new byte[(cdxmlText!.Length + 1) * sizeof(char)];
            Encoding.Unicode.GetBytes(cdxmlText!, 0, cdxmlText!.Length, unicodeBytes, 0);
        }

        bool hasValidMdlct = mdlctBytes != null &&
                             mdlctBytes.Length >= 12 &&
                             mdlctBytes.Length <= MoleculeRenderer.MaxCdxBinaryBytes;

        // Tier 1: Direct Win32 single-transaction multi-format clipboard write
        bool win32Ok = TryWithOpenClipboard(maxRetries, delayMs, maxRetryCap: 4, () =>
        {
            EmptyClipboard();
            bool anyOk = false;

            if (hasValidCdx && CfChemDrawInterchange != 0 &&
                SetGlobalBytesOnOpenClipboard(CfChemDrawInterchange, cdxBytes!))
            {
                anyOk = true;
            }

            if (cdxmlUtf8 != null && cdxmlUtf8.Length > 0)
            {
                if (CfChemDrawXml != 0 && SetGlobalBytesOnOpenClipboard(CfChemDrawXml, cdxmlUtf8))
                    anyOk = true;
                if (CfMimeCdxml != 0)
                    SetGlobalBytesOnOpenClipboard(CfMimeCdxml, cdxmlUtf8);
            }

            if (hasValidMdlct && CfMdlct != 0)
                SetGlobalBytesOnOpenClipboard(CfMdlct, mdlctBytes!);

            if (unicodeBytes != null && SetGlobalBytesOnOpenClipboard(CF_UNICODETEXT, unicodeBytes))
                anyOk = true;

            return anyOk;
        });

        if (win32Ok)
            return true;

        // Tier 2: STA OLE DataObject fallback
        try
        {
            var dataObject = new DataObject();
            if (hasValidCdx)
                dataObject.SetData(FormatChemDrawInterchange, false, new MemoryStream(cdxBytes!));
            if (cdxmlUtf8 != null && cdxmlUtf8.Length > 0)
            {
                dataObject.SetData(FormatChemDrawXml, false, new MemoryStream(cdxmlUtf8));
                dataObject.SetData(FormatMimeCdxml, false, new MemoryStream(cdxmlUtf8));
            }
            if (hasValidMdlct)
                dataObject.SetData(FormatMdlct, false, new MemoryStream(mdlctBytes!));
            if (hasCdxml)
            {
                dataObject.SetData(DataFormats.UnicodeText, true, cdxmlText!);
                dataObject.SetData(DataFormats.Text, true, cdxmlText!);
            }

            return SetDataObject(dataObject, cdxmlText, maxRetries, delayMs);
        }
        catch
        {
            return hasCdxml && SetText(cdxmlText, maxRetries, delayMs);
        }
    }

    public static bool ContainsChemDrawFormat()
    {
        return (CfChemDrawInterchange != 0 && IsClipboardFormatAvailable(CfChemDrawInterchange)) ||
               (CfChemDrawXml != 0 && IsClipboardFormatAvailable(CfChemDrawXml)) ||
               (CfMimeCdxml != 0 && IsClipboardFormatAvailable(CfMimeCdxml)) ||
               (CfMdlct != 0 && IsClipboardFormatAvailable(CfMdlct)) ||
               (CfMdlCtUnderscore != 0 && IsClipboardFormatAvailable(CfMdlCtUnderscore));
    }

    private static string? DecodeNullTrimmedUtf8(byte[]? raw)
    {
        if (raw == null || raw.Length == 0)
            return null;

        int nullIdx = Array.IndexOf(raw, (byte)0);
        int len = nullIdx >= 0 ? nullIdx : raw.Length;
        if (len <= 0)
            return null;

        var text = Encoding.UTF8.GetString(raw, 0, len);
        if (text.Length > 0 && text[0] == '\uFEFF')
            text = text.Substring(1);

        return string.IsNullOrWhiteSpace(text) ? null : text.Trim();
    }

    private static void DecodeChemDrawRawBuffers(
        byte[]? rawCdx,
        byte[]? rawXml,
        byte[]? rawMimeXml,
        byte[]? rawMdlct,
        byte[]? rawMdlctAlt,
        out byte[]? cdxBytes,
        out string? cdxmlText,
        out string? mdlctMolBlock)
    {
        cdxBytes = MoleculeRenderer.HasCdxMagicHeader(rawCdx) ? rawCdx : null;
        cdxmlText = null;
        mdlctMolBlock = null;

        var decodedXml = DecodeNullTrimmedUtf8(rawXml);
        if (MoleculeRenderer.IsCdxml(decodedXml))
        {
            cdxmlText = decodedXml;
        }
        else
        {
            var decodedMimeXml = DecodeNullTrimmedUtf8(rawMimeXml);
            if (MoleculeRenderer.IsCdxml(decodedMimeXml))
                cdxmlText = decodedMimeXml;
        }

        if (MoleculeRenderer.TryDecodeMdlctBytes(rawMdlct, out var decodedMdlct))
            mdlctMolBlock = decodedMdlct;
        else if (MoleculeRenderer.TryDecodeMdlctBytes(rawMdlctAlt, out var decodedMdlctAlt))
            mdlctMolBlock = decodedMdlctAlt;
    }

    /// <summary>
    /// Inspects Windows clipboard chemical formats in priority order in a single Win32 clipboard lock:
    /// 1. Binary CDX ("ChemDraw Interchange Format", verified against VjCD0100 header)
    /// 2. ChemDraw XML ("ChemDraw XML" / "chemical/x-cdxml")
    /// 3. Windows MDLCT ("MDLCT" / "MDL_CT", decoded into standard Molfile/RXN text)
    /// Populates every valid format currently present on the clipboard.
    /// </summary>
    public static bool TryGetChemDrawClipboardPayload(
        out byte[]? cdxBytes,
        out string? cdxmlText,
        out string? mdlctMolBlock,
        int maxRetries = 3,
        int delayMs = 15)
    {
        cdxBytes = null;
        cdxmlText = null;
        mdlctMolBlock = null;

        if (!ContainsChemDrawFormat())
            return false;

        byte[]? rawCdx = null;
        byte[]? rawXml = null;
        byte[]? rawMimeXml = null;
        byte[]? rawMdlct = null;
        byte[]? rawMdlctAlt = null;

        // Tier 1: Single OpenClipboard session for all present chemical formats
        bool win32Opened = TryWithOpenClipboard(maxRetries, delayMs, maxRetryCap: 3, () =>
        {
            rawCdx = ReadBinaryFormatFromOpenClipboard(CfChemDrawInterchange, MoleculeRenderer.MaxCdxBinaryBytes);
            rawXml = ReadBinaryFormatFromOpenClipboard(CfChemDrawXml, MoleculeRenderer.MaxCdxBinaryBytes);
            if (rawXml == null)
                rawMimeXml = ReadBinaryFormatFromOpenClipboard(CfMimeCdxml, MoleculeRenderer.MaxCdxBinaryBytes);
            rawMdlct = ReadBinaryFormatFromOpenClipboard(CfMdlct, MoleculeRenderer.MaxCdxBinaryBytes);
            if (rawMdlct == null)
                rawMdlctAlt = ReadBinaryFormatFromOpenClipboard(CfMdlCtUnderscore, MoleculeRenderer.MaxCdxBinaryBytes);
            return true;
        });

        if (win32Opened)
        {
            DecodeChemDrawRawBuffers(rawCdx, rawXml, rawMimeXml, rawMdlct, rawMdlctAlt, out cdxBytes, out cdxmlText, out mdlctMolBlock);
            if (cdxBytes != null || !string.IsNullOrWhiteSpace(cdxmlText) || !string.IsNullOrWhiteSpace(mdlctMolBlock))
                return true;
        }

        // Tier 2: Per-format fallback (includes STA OLE Clipboard path)
        if (cdxBytes == null &&
            TryGetBinaryFormat(CfChemDrawInterchange, FormatChemDrawInterchange, out var fbCdx, MoleculeRenderer.MaxCdxBinaryBytes, maxRetries, delayMs) &&
            MoleculeRenderer.HasCdxMagicHeader(fbCdx))
        {
            cdxBytes = fbCdx;
        }

        if (cdxmlText == null &&
            TryGetBinaryFormat(CfChemDrawXml, FormatChemDrawXml, out var fbXml, MoleculeRenderer.MaxCdxBinaryBytes, maxRetries, delayMs))
        {
            var decodedXml = DecodeNullTrimmedUtf8(fbXml);
            if (MoleculeRenderer.IsCdxml(decodedXml))
                cdxmlText = decodedXml;
        }

        if (cdxmlText == null &&
            TryGetBinaryFormat(CfMimeCdxml, FormatMimeCdxml, out var fbMimeXml, MoleculeRenderer.MaxCdxBinaryBytes, maxRetries, delayMs))
        {
            var decodedXml = DecodeNullTrimmedUtf8(fbMimeXml);
            if (MoleculeRenderer.IsCdxml(decodedXml))
                cdxmlText = decodedXml;
        }

        if (mdlctMolBlock == null)
        {
            if (TryGetBinaryFormat(CfMdlct, FormatMdlct, out var fbMdlct, MoleculeRenderer.MaxCdxBinaryBytes, maxRetries, delayMs) &&
                MoleculeRenderer.TryDecodeMdlctBytes(fbMdlct, out var decodedMdlct))
            {
                mdlctMolBlock = decodedMdlct;
            }
            else if (TryGetBinaryFormat(CfMdlCtUnderscore, FormatMdlCtUnderscore, out var fbMdlctAlt, MoleculeRenderer.MaxCdxBinaryBytes, maxRetries, delayMs) &&
                     MoleculeRenderer.TryDecodeMdlctBytes(fbMdlctAlt, out var decodedMdlctAlt))
            {
                mdlctMolBlock = decodedMdlctAlt;
            }
        }

        return cdxBytes != null || !string.IsNullOrWhiteSpace(cdxmlText) || !string.IsNullOrWhiteSpace(mdlctMolBlock);
    }

    /// <summary>
    /// Returns the highest-priority chemical structure string from the Windows clipboard for Paste Structure:
    /// binary CDX ("CDX:&lt;base64&gt;") -> ChemDraw XML -> decoded MDLCT Molfile/RXN -> plain Unicode text.
    /// </summary>
    public static string? GetPasteStructureClipboardText(int maxRetries = 3, int delayMs = 15)
    {
        if (TryGetChemDrawClipboardPayload(out var cdxBytes, out var cdxmlText, out var mdlctMolBlock, maxRetries, delayMs))
        {
            if (cdxBytes != null)
                return "CDX:" + Convert.ToBase64String(cdxBytes);
            if (!string.IsNullOrWhiteSpace(cdxmlText))
                return cdxmlText;
            if (!string.IsNullOrWhiteSpace(mdlctMolBlock))
                return mdlctMolBlock;
        }

        return ContainsText() ? GetText(maxRetries, delayMs) : null;
    }

    private static (Func<string?> Cdx, Func<string?> Cdxml, Func<string?> Mdlct, Func<string?> Text) CreatePasteClipboardProviders(
        Func<string?, string?>? plainTextCleaner,
        int maxRetries,
        int delayMs)
    {
        bool loadedChem = false;
        byte[]? cachedCdx = null;
        string? cachedCdxml = null;
        string? cachedMdlct = null;

        void EnsureLoaded()
        {
            if (loadedChem) return;
            loadedChem = true;
            TryGetChemDrawClipboardPayload(out cachedCdx, out cachedCdxml, out cachedMdlct, maxRetries, delayMs);
        }

        return (
            () => { EnsureLoaded(); return cachedCdx != null ? "CDX:" + Convert.ToBase64String(cachedCdx) : null; },
            () => { EnsureLoaded(); return cachedCdxml; },
            () => { EnsureLoaded(); return cachedMdlct; },
            () =>
            {
                if (!ContainsText()) return null;
                var txt = GetText(maxRetries, delayMs);
                return plainTextCleaner != null ? plainTextCleaner(txt) : txt;
            });
    }

    /// <summary>
    /// Appends prioritized lazy clipboard candidates (binary CDX -> ChemDraw XML -> MDLCT -> plain text)
    /// so if a higher-priority binary format fails to parse, Paste Structure transparently falls back
    /// to any companion XML, MDLCT, or plain-text payload on the same clipboard.
    /// </summary>
    public static void AppendPasteStructureClipboardCandidates(
        ICollection<PasteStructureCandidate> target,
        int maxRetries = 3,
        int delayMs = 15)
    {
        if (target == null) return;
        var (cdx, cdxml, mdlct, text) = CreatePasteClipboardProviders(null, maxRetries, delayMs);
        target.Add(new PasteStructureCandidate(cdx));
        target.Add(new PasteStructureCandidate(cdxml));
        target.Add(new PasteStructureCandidate(mdlct));
        target.Add(new PasteStructureCandidate(text));
    }

    /// <summary>
    /// Tagged overload of <see cref="AppendPasteStructureClipboardCandidates(ICollection{PasteStructureCandidate}, int, int)"/>
    /// for Word and PowerPoint Paste Structure workflows.
    /// </summary>
    public static void AppendPasteStructureClipboardCandidates<TTag>(
        ICollection<PasteStructureCandidate<TTag>> target,
        TTag clipboardTag,
        Func<string?, string?>? plainTextCleaner = null,
        int maxRetries = 3,
        int delayMs = 15)
    {
        if (target == null) return;
        var (cdx, cdxml, mdlct, text) = CreatePasteClipboardProviders(plainTextCleaner, maxRetries, delayMs);
        target.Add(new PasteStructureCandidate<TTag>(cdx, clipboardTag));
        target.Add(new PasteStructureCandidate<TTag>(cdxml, clipboardTag));
        target.Add(new PasteStructureCandidate<TTag>(mdlct, clipboardTag));
        target.Add(new PasteStructureCandidate<TTag>(text, clipboardTag));
    }
}
