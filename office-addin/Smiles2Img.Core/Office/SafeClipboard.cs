using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using Smiles2Img.Rendering;

namespace Smiles2Img.Office;

/// <summary>
/// Multi-tier clipboard helper handling momentary OLE clipboard locks (CLIPBRD_E_CANT_OPEN)
/// via direct Win32 User32/Kernel32 calls with bounded retries (<= 250ms total) and STA OLE fallback.
/// Supports rich text/HTML as well as native ChemDraw binary CDX, CDXML, and MDLCT clipboard formats.
/// </summary>
public static class SafeClipboard
{
    public const string FormatChemDrawInterchange = "ChemDraw Interchange Format";
    public const string FormatChemDrawXml = "ChemDraw XML";
    public const string FormatMimeCdxml = "chemical/x-cdxml";
    public const string FormatMdlct = "MDLCT";
    public const string FormatMdlCtUnderscore = "MDL_CT";

    private const uint CF_UNICODETEXT = 13;
    private const uint GMEM_MOVEABLE = 0x0002;

    private static readonly uint CfHtmlFormat = RegisterClipboardFormat("HTML Format");
    private static readonly uint CfChemDrawInterchange = RegisterClipboardFormat(FormatChemDrawInterchange);
    private static readonly uint CfChemDrawXml = RegisterClipboardFormat(FormatChemDrawXml);
    private static readonly uint CfMimeCdxml = RegisterClipboardFormat(FormatMimeCdxml);
    private static readonly uint CfMdlct = RegisterClipboardFormat(FormatMdlct);
    private static readonly uint CfMdlCtUnderscore = RegisterClipboardFormat(FormatMdlCtUnderscore);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool OpenClipboard(IntPtr hWndNewOwner);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool CloseClipboard();

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool EmptyClipboard();

    [DllImport("user32.dll", SetLastError = true)]
    private static extern IntPtr SetClipboardData(uint uFormat, IntPtr hMem);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern IntPtr GetClipboardData(uint uFormat);

    [DllImport("user32.dll", SetLastError = true)]
    private static extern bool IsClipboardFormatAvailable(uint format);

    [DllImport("user32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern uint RegisterClipboardFormat(string lpszFormat);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr GlobalAlloc(uint uFlags, UIntPtr dwBytes);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr GlobalLock(IntPtr hMem);

    [DllImport("kernel32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GlobalUnlock(IntPtr hMem);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern IntPtr GlobalFree(IntPtr hMem);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern UIntPtr GlobalSize(IntPtr hMem);

    private static T RunInSta<T>(Func<T> func)
    {
        if (Thread.CurrentThread.GetApartmentState() == ApartmentState.STA)
            return func();

        T result = default!;
        Exception? threadEx = null;
        var thread = new Thread(() =>
        {
            try { result = func(); }
            catch (Exception ex) { threadEx = ex; }
        });
        thread.SetApartmentState(ApartmentState.STA);
        thread.IsBackground = true;
        thread.Start();
        thread.Join();

        if (threadEx != null) throw threadEx;
        return result;
    }

    private static bool RetryOleAction(Action action, int maxRetries, int delayMs)
    {
        int boundedRetries = Math.Max(1, Math.Min(maxRetries, 3));
        int boundedDelay = Math.Max(5, Math.Min(delayMs, 25));
        for (int i = 0; i < boundedRetries; i++)
        {
            try
            {
                action();
                return true;
            }
            catch (ExternalException)
            {
                if (i < boundedRetries - 1)
                    Thread.Sleep(boundedDelay * (i + 1));
            }
            catch
            {
                break;
            }
        }
        return false;
    }

    private static bool SetGlobalBytesOnOpenClipboard(uint format, byte[] bytes)
    {
        if (format == 0 || bytes == null || bytes.Length == 0)
            return false;

        IntPtr hGlobal = GlobalAlloc(GMEM_MOVEABLE, (UIntPtr)bytes.Length);
        if (hGlobal == IntPtr.Zero)
            return false;

        try
        {
            IntPtr targetPtr = GlobalLock(hGlobal);
            if (targetPtr == IntPtr.Zero)
                return false;

            try
            {
                Marshal.Copy(bytes, 0, targetPtr, bytes.Length);
            }
            finally
            {
                GlobalUnlock(hGlobal);
            }

            if (SetClipboardData(format, hGlobal) != IntPtr.Zero)
            {
                hGlobal = IntPtr.Zero;
                return true;
            }
            return false;
        }
        finally
        {
            if (hGlobal != IntPtr.Zero)
                GlobalFree(hGlobal);
        }
    }

    private static bool TrySetWin32TextAndHtml(string text, string? cfHtml = null, int maxRetries = 4, int delayMs = 20)
    {
        byte[] unicodeBytes = new byte[(text.Length + 1) * sizeof(char)];
        Encoding.Unicode.GetBytes(text, 0, text.Length, unicodeBytes, 0);

        byte[]? htmlBytes = null;
        uint htmlFormat = 0;
        if (!string.IsNullOrEmpty(cfHtml))
        {
            htmlFormat = CfHtmlFormat;
            int utf8Count = Encoding.UTF8.GetByteCount(cfHtml!);
            htmlBytes = new byte[utf8Count + 1];
            Encoding.UTF8.GetBytes(cfHtml!, 0, cfHtml!.Length, htmlBytes, 0);
        }

        int boundedRetries = Math.Max(1, Math.Min(maxRetries, 4));
        int boundedDelay = Math.Max(5, Math.Min(delayMs, 25));
        for (int i = 0; i < boundedRetries; i++)
        {
            if (OpenClipboard(IntPtr.Zero))
            {
                try
                {
                    EmptyClipboard();
                    bool textOk = SetGlobalBytesOnOpenClipboard(CF_UNICODETEXT, unicodeBytes);
                    if (htmlBytes != null && htmlFormat != 0)
                    {
                        SetGlobalBytesOnOpenClipboard(htmlFormat, htmlBytes);
                    }
                    if (textOk)
                        return true;
                }
                finally
                {
                    CloseClipboard();
                }
            }

            if (i < boundedRetries - 1)
                Thread.Sleep(boundedDelay * (i + 1));
        }
        return false;
    }

    private static string? TryGetWin32UnicodeText(int maxRetries = 3, int delayMs = 15)
    {
        if (!IsClipboardFormatAvailable(CF_UNICODETEXT))
            return null;

        int boundedRetries = Math.Max(1, Math.Min(maxRetries, 3));
        int boundedDelay = Math.Max(5, Math.Min(delayMs, 25));
        for (int i = 0; i < boundedRetries; i++)
        {
            if (OpenClipboard(IntPtr.Zero))
            {
                try
                {
                    IntPtr hData = GetClipboardData(CF_UNICODETEXT);
                    if (hData == IntPtr.Zero)
                        return null;

                    IntPtr ptr = GlobalLock(hData);
                    if (ptr == IntPtr.Zero)
                        return null;

                    try
                    {
                        return Marshal.PtrToStringUni(ptr);
                    }
                    finally
                    {
                        GlobalUnlock(hData);
                    }
                }
                finally
                {
                    CloseClipboard();
                }
            }

            if (i < boundedRetries - 1)
                Thread.Sleep(boundedDelay * (i + 1));
        }
        return null;
    }

    public static bool SetText(string? text, int maxRetries = 4, int delayMs = 20)
    {
        if (string.IsNullOrEmpty(text))
            return false;

        // Tier 1: Direct Win32 kernel clipboard (thread-agnostic, does not require OLE flush)
        if (TrySetWin32TextAndHtml(text!, null, maxRetries, delayMs))
            return true;

        // Tier 2: STA OLE Clipboard fallback (single inner retry to keep worst-case latency <= 250ms)
        try
        {
            if (RunInSta(() => RetryOleAction(() => Clipboard.SetDataObject(text!, true, 2, 15), 2, 15)))
                return true;
        }
        catch { }

        return false;
    }

    public static bool SetImage(Image? image, int maxRetries = 3, int delayMs = 20)
    {
        if (image == null)
            return false;

        try
        {
            return RunInSta(() => RetryOleAction(() => Clipboard.SetImage(image), maxRetries, delayMs));
        }
        catch
        {
            return false;
        }
    }

    public static bool SetDataObject(DataObject dataObject, string? fallbackPlainText = null, int maxRetries = 3, int delayMs = 20)
    {
        try
        {
            if (RunInSta(() => RetryOleAction(() => Clipboard.SetDataObject(dataObject, true, 2, 15), maxRetries, delayMs)))
                return true;
        }
        catch { }

        return !string.IsNullOrEmpty(fallbackPlainText) && SetText(fallbackPlainText, maxRetries, delayMs);
    }

    /// <summary>
    /// Wrap standard HTML in Windows CF_HTML (Clipboard Format HTML) with byte-accurate UTF-8 offsets.
    /// </summary>
    public static string WrapInCfHtml(string htmlSnippet)
    {
        const string headerTemplate =
            "Version:0.9\r\n" +
            "StartHTML:{0:D8}\r\n" +
            "EndHTML:{1:D8}\r\n" +
            "StartFragment:{2:D8}\r\n" +
            "EndFragment:{3:D8}\r\n";

        const string preFragment = "<!DOCTYPE html><html><body><!--StartFragment-->";
        const string postFragment = "<!--EndFragment--></body></html>";

        var utf8 = Encoding.UTF8;
        int startHtml = utf8.GetByteCount(string.Format(System.Globalization.CultureInfo.InvariantCulture, headerTemplate, 0, 0, 0, 0));
        int startFragment = startHtml + utf8.GetByteCount(preFragment);
        int endFragment = startFragment + utf8.GetByteCount(htmlSnippet);
        int endHtml = endFragment + utf8.GetByteCount(postFragment);

        string header = string.Format(System.Globalization.CultureInfo.InvariantCulture, headerTemplate, startHtml, endHtml, startFragment, endFragment);
        return header + preFragment + htmlSnippet + postFragment;
    }

    /// <summary>
    /// Sets both Plain Text and rich HTML table on the clipboard with bounded retry resilience.
    /// Pasting in Word/PowerPoint renders a rich formatted table, while Notepad/Excel gets clean text.
    /// </summary>
    public static bool SetTextAndHtml(string? plainText, string? htmlSnippet = null, int maxRetries = 4, int delayMs = 20)
    {
        if (string.IsNullOrEmpty(plainText))
            return false;

        if (string.IsNullOrWhiteSpace(htmlSnippet))
            return SetText(plainText, maxRetries, delayMs);

        string cfHtml = WrapInCfHtml(htmlSnippet!);

        // Tier 1: Direct Win32 kernel clipboard with both CF_UNICODETEXT and CF_HTML
        if (TrySetWin32TextAndHtml(plainText!, cfHtml, maxRetries, delayMs))
            return true;

        // Tier 2: STA OLE Clipboard fallback
        var dataObject = new DataObject();
        dataObject.SetData(DataFormats.UnicodeText, plainText!);
        dataObject.SetData(DataFormats.Text, plainText!);
        try
        {
            byte[] utf8Bytes = Encoding.UTF8.GetBytes(cfHtml);
            dataObject.SetData(DataFormats.Html, new MemoryStream(utf8Bytes));
        }
        catch { }

        return SetDataObject(dataObject, plainText, maxRetries, delayMs);
    }

    public static string? GetText(int maxRetries = 3, int delayMs = 15)
    {
        var win32Text = TryGetWin32UnicodeText(maxRetries, delayMs);
        if (!string.IsNullOrEmpty(win32Text))
            return win32Text;

        try
        {
            var oleText = RunInSta(() =>
            {
                int boundedRetries = Math.Max(1, Math.Min(maxRetries, 3));
                int boundedDelay = Math.Max(5, Math.Min(delayMs, 25));
                for (int i = 0; i < boundedRetries; i++)
                {
                    try
                    {
                        return Clipboard.ContainsText() ? Clipboard.GetText() : null;
                    }
                    catch (ExternalException)
                    {
                        if (i < boundedRetries - 1)
                            Thread.Sleep(boundedDelay * (i + 1));
                    }
                    catch
                    {
                        break;
                    }
                }
                return null;
            });

            if (!string.IsNullOrEmpty(oleText))
                return oleText;
        }
        catch { }

        return null;
    }

    public static bool ContainsText()
    {
        if (IsClipboardFormatAvailable(CF_UNICODETEXT))
            return true;

        try
        {
            if (RunInSta(Clipboard.ContainsText))
                return true;
        }
        catch { }

        return false;
    }

    public static bool ContainsHtml()
    {
        uint htmlFormat = CfHtmlFormat;
        if (htmlFormat != 0 && IsClipboardFormatAvailable(htmlFormat))
            return true;

        try
        {
            if (RunInSta(() => Clipboard.ContainsData(DataFormats.Html)))
                return true;
        }
        catch { }

        return false;
    }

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
        int boundedRetries = Math.Max(1, Math.Min(maxRetries, 4));
        int boundedDelay = Math.Max(5, Math.Min(delayMs, 25));
        for (int i = 0; i < boundedRetries; i++)
        {
            if (OpenClipboard(IntPtr.Zero))
            {
                try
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

                    if (anyOk)
                        return true;
                }
                finally
                {
                    CloseClipboard();
                }
            }

            if (i < boundedRetries - 1)
                Thread.Sleep(boundedDelay * (i + 1));
        }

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
        if ((CfChemDrawInterchange != 0 && IsClipboardFormatAvailable(CfChemDrawInterchange)) ||
            (CfChemDrawXml != 0 && IsClipboardFormatAvailable(CfChemDrawXml)) ||
            (CfMimeCdxml != 0 && IsClipboardFormatAvailable(CfMimeCdxml)) ||
            (CfMdlct != 0 && IsClipboardFormatAvailable(CfMdlct)) ||
            (CfMdlCtUnderscore != 0 && IsClipboardFormatAvailable(CfMdlCtUnderscore)))
        {
            return true;
        }
        return false;
    }

    /// <summary>
    /// Reads a raw binary Windows clipboard format with bounded retry and size guard (<= 10 MB).
    /// </summary>
    public static bool TryGetBinaryFormat(
        uint formatId,
        string formatName,
        out byte[]? data,
        int maxBytes = MoleculeRenderer.MaxCdxBinaryBytes,
        int maxRetries = 3,
        int delayMs = 15)
    {
        data = null;
        if (formatId == 0 || !IsClipboardFormatAvailable(formatId))
            return false;

        int boundedRetries = Math.Max(1, Math.Min(maxRetries, 3));
        int boundedDelay = Math.Max(5, Math.Min(delayMs, 25));
        for (int i = 0; i < boundedRetries; i++)
        {
            if (OpenClipboard(IntPtr.Zero))
            {
                try
                {
                    IntPtr hData = GetClipboardData(formatId);
                    if (hData == IntPtr.Zero)
                        return false;

                    ulong rawSize = GlobalSize(hData).ToUInt64();
                    if (rawSize == 0 || rawSize > (ulong)maxBytes)
                        return false;

                    IntPtr ptr = GlobalLock(hData);
                    if (ptr == IntPtr.Zero)
                        return false;

                    try
                    {
                        var buffer = new byte[(int)rawSize];
                        Marshal.Copy(ptr, buffer, 0, buffer.Length);
                        data = buffer;
                        return true;
                    }
                    finally
                    {
                        GlobalUnlock(hData);
                    }
                }
                finally
                {
                    CloseClipboard();
                }
            }

            if (i < boundedRetries - 1)
                Thread.Sleep(boundedDelay * (i + 1));
        }

        // Tier 2: STA OLE Clipboard fallback
        if (!string.IsNullOrEmpty(formatName))
        {
            try
            {
                var oleBytes = RunInSta(() =>
                {
                    try
                    {
                        var obj = Clipboard.GetData(formatName);
                        if (obj is MemoryStream ms)
                        {
                            if (ms.Length > 0 && ms.Length <= maxBytes)
                                return ms.ToArray();
                        }
                        else if (obj is byte[] arr && arr.Length > 0 && arr.Length <= maxBytes)
                        {
                            return arr;
                        }
                        else if (obj is string s && !string.IsNullOrEmpty(s))
                        {
                            var utf8 = Encoding.UTF8.GetBytes(s);
                            if (utf8.Length <= maxBytes)
                                return utf8;
                        }
                    }
                    catch { }
                    return null;
                });

                if (oleBytes != null && oleBytes.Length > 0)
                {
                    data = oleBytes;
                    return true;
                }
            }
            catch { }
        }

        return false;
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

    /// <summary>
    /// Inspects Windows clipboard chemical formats in priority order:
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

        if (TryGetBinaryFormat(CfChemDrawInterchange, FormatChemDrawInterchange, out var rawCdx, MoleculeRenderer.MaxCdxBinaryBytes, maxRetries, delayMs) &&
            MoleculeRenderer.HasCdxMagicHeader(rawCdx))
        {
            cdxBytes = rawCdx;
        }

        if (TryGetBinaryFormat(CfChemDrawXml, FormatChemDrawXml, out var rawXml, MoleculeRenderer.MaxCdxBinaryBytes, maxRetries, delayMs))
        {
            var decodedXml = DecodeNullTrimmedUtf8(rawXml);
            if (MoleculeRenderer.IsCdxml(decodedXml))
                cdxmlText = decodedXml;
        }

        if (cdxmlText == null &&
            TryGetBinaryFormat(CfMimeCdxml, FormatMimeCdxml, out var rawMimeXml, MoleculeRenderer.MaxCdxBinaryBytes, maxRetries, delayMs))
        {
            var decodedXml = DecodeNullTrimmedUtf8(rawMimeXml);
            if (MoleculeRenderer.IsCdxml(decodedXml))
                cdxmlText = decodedXml;
        }

        if (TryGetBinaryFormat(CfMdlct, FormatMdlct, out var rawMdlct, MoleculeRenderer.MaxCdxBinaryBytes, maxRetries, delayMs) &&
            MoleculeRenderer.TryDecodeMdlctBytes(rawMdlct, out var decodedMdlct))
        {
            mdlctMolBlock = decodedMdlct;
        }
        else if (TryGetBinaryFormat(CfMdlCtUnderscore, FormatMdlCtUnderscore, out var rawMdlctAlt, MoleculeRenderer.MaxCdxBinaryBytes, maxRetries, delayMs) &&
                 MoleculeRenderer.TryDecodeMdlctBytes(rawMdlctAlt, out var decodedMdlctAlt))
        {
            mdlctMolBlock = decodedMdlctAlt;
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

        target.Add(new PasteStructureCandidate(() =>
        {
            EnsureLoaded();
            return cachedCdx != null ? "CDX:" + Convert.ToBase64String(cachedCdx) : null;
        }));
        target.Add(new PasteStructureCandidate(() =>
        {
            EnsureLoaded();
            return cachedCdxml;
        }));
        target.Add(new PasteStructureCandidate(() =>
        {
            EnsureLoaded();
            return cachedMdlct;
        }));
        target.Add(new PasteStructureCandidate(() => ContainsText() ? GetText(maxRetries, delayMs) : null));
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

        target.Add(new PasteStructureCandidate<TTag>(() =>
        {
            EnsureLoaded();
            return cachedCdx != null ? "CDX:" + Convert.ToBase64String(cachedCdx) : null;
        }, clipboardTag));
        target.Add(new PasteStructureCandidate<TTag>(() =>
        {
            EnsureLoaded();
            return cachedCdxml;
        }, clipboardTag));
        target.Add(new PasteStructureCandidate<TTag>(() =>
        {
            EnsureLoaded();
            return cachedMdlct;
        }, clipboardTag));
        target.Add(new PasteStructureCandidate<TTag>(() =>
        {
            if (!ContainsText()) return null;
            var txt = GetText(maxRetries, delayMs);
            return plainTextCleaner != null ? plainTextCleaner(txt) : txt;
        }, clipboardTag));
    }
}
