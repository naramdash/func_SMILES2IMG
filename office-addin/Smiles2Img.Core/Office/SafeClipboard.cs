using System;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace Smiles2Img.Office;

/// <summary>
/// Multi-tier clipboard helper handling momentary OLE clipboard locks (CLIPBRD_E_CANT_OPEN)
/// via direct Win32 User32/Kernel32 calls with bounded retries (<= 250ms total) and STA OLE fallback.
/// </summary>
public static class SafeClipboard
{
    private const uint CF_UNICODETEXT = 13;
    private const uint GMEM_MOVEABLE = 0x0002;

    private static readonly uint CfHtmlFormat = RegisterClipboardFormat("HTML Format");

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

    private static bool SetGlobalBytesOnOpenClipboard(uint format, byte[] bytesWithNullTerminator)
    {
        IntPtr hGlobal = GlobalAlloc(GMEM_MOVEABLE, (UIntPtr)bytesWithNullTerminator.Length);
        if (hGlobal == IntPtr.Zero)
            return false;

        try
        {
            IntPtr targetPtr = GlobalLock(hGlobal);
            if (targetPtr == IntPtr.Zero)
                return false;

            try
            {
                Marshal.Copy(bytesWithNullTerminator, 0, targetPtr, bytesWithNullTerminator.Length);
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
}
