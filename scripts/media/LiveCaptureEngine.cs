using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Automation;

public static class LiveCaptureEngine
{
    public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

    [StructLayout(LayoutKind.Sequential)]
    public struct RECT { public int L, T, R, B; }

    [StructLayout(LayoutKind.Sequential)]
    public struct INPUT
    {
        public uint type;
        public MOUSEINPUT mi;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct MOUSEINPUT
    {
        public int dx;
        public int dy;
        public uint mouseData;
        public uint dwFlags;
        public uint time;
        public IntPtr dwExtraInfo;
    }

    [DllImport("user32.dll")] public static extern bool SetProcessDpiAwarenessContext(IntPtr val);
    [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
    [DllImport("user32.dll")] public static extern uint GetDpiForWindow(IntPtr hwnd);
    [DllImport("user32.dll")] public static extern uint GetDpiForSystem();
    [DllImport("user32.dll")] public static extern bool SetWindowPos(IntPtr h, IntPtr after, int x, int y, int cx, int cy, uint flags);
    [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int nCmdShow);
    [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
    [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint f);
    [DllImport("user32.dll")] public static extern bool UpdateWindow(IntPtr h);
    [DllImport("user32.dll")] public static extern bool RedrawWindow(IntPtr h, IntPtr lprcUpdate, IntPtr hrgnUpdate, uint flags);
    [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
    [DllImport("user32.dll")] public static extern bool EnumWindows(EnumWindowsProc f, IntPtr l);
    [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr p, EnumWindowsProc f, IntPtr l);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int c);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int c);
    [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint p);
    [DllImport("user32.dll")] public static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
    [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
    [DllImport("user32.dll")] public static extern bool SetCursorPos(int x, int y);
    [DllImport("user32.dll")] public static extern uint SendInput(uint n, INPUT[] inputs, int size);

    private const uint RDW_INVALIDATE = 0x0001;
    private const uint RDW_UPDATENOW = 0x0100;
    private const uint RDW_ALLCHILDREN = 0x0080;

    public static void InitDpi()
    {
        try { if (SetProcessDpiAwarenessContext(new IntPtr(-4))) return; } catch { }
        try { SetProcessDPIAware(); } catch { }
    }

    public static double GetWindowDpiScale(IntPtr hwnd)
    {
        uint dpi = 0;
        try { if (hwnd != IntPtr.Zero) dpi = GetDpiForWindow(hwnd); } catch { }
        if (dpi == 0)
        {
            try { dpi = GetDpiForSystem(); } catch { }
        }
        if (dpi < 96) dpi = 96;
        return dpi / 96.0;
    }

    public static Size GetWindowSize(IntPtr hwnd)
    {
        RECT mr;
        if (hwnd == IntPtr.Zero || !GetWindowRect(hwnd, out mr)) return Size.Empty;
        return new Size(Math.Max(0, mr.R - mr.L), Math.Max(0, mr.B - mr.T));
    }

    public static uint GetPidForHwnd(IntPtr hwnd)
    {
        uint p;
        GetWindowThreadProcessId(hwnd, out p);
        return p;
    }

    public static void FlushWindowPaint(IntPtr hwnd)
    {
        if (hwnd == IntPtr.Zero) return;
        try
        {
            RedrawWindow(hwnd, IntPtr.Zero, IntPtr.Zero, RDW_INVALIDATE | RDW_UPDATENOW | RDW_ALLCHILDREN);
            UpdateWindow(hwnd);
        }
        catch { }
    }

    public static Bitmap PrintWindowToBitmap(IntPtr hwnd, int width, int height, uint flags, out bool succeeded)
    {
        var bmp = new Bitmap(width, height, PixelFormat.Format32bppArgb);
        succeeded = false;
        using (var g = Graphics.FromImage(bmp))
        {
            var hdc = g.GetHdc();
            try
            {
                succeeded = PrintWindow(hwnd, hdc, flags);
            }
            finally
            {
                g.ReleaseHdc(hdc);
            }
        }
        return bmp;
    }

    public static void SetMainWindowSize(IntPtr hwnd, int x, int y, int w, int h)
    {
        ShowWindow(hwnd, 9); // SW_RESTORE
        SetWindowPos(hwnd, IntPtr.Zero, x, y, w, h, 0x0040);
        FlushWindowPaint(hwnd);
    }

    public static Size SetMainWindowSizeLogical(IntPtr hwnd, int logicalX, int logicalY, int logicalW, int logicalH)
    {
        ShowWindow(hwnd, 9); // SW_RESTORE
        SetWindowPos(hwnd, IntPtr.Zero, logicalX, logicalY, 800, 450, 0x0040);
        Thread.Sleep(60);

        double scale = GetWindowDpiScale(hwnd);
        int physX = (int)Math.Round(logicalX * scale);
        int physY = (int)Math.Round(logicalY * scale);
        int physW = ((int)Math.Round(logicalW * scale) / 2) * 2;
        int physH = ((int)Math.Round(logicalH * scale) / 2) * 2;

        try
        {
            var bounds = System.Windows.Forms.Screen.FromHandle(hwnd).Bounds;
            int maxW = Math.Max(640, bounds.Width - 16);
            int maxH = Math.Max(360, bounds.Height - 16);
            if (physW > maxW || physH > maxH)
            {
                double clamp = Math.Min((double)maxW / physW, (double)maxH / physH);
                physW = ((int)Math.Floor(physW * clamp) / 2) * 2;
                physH = ((int)Math.Floor(physH * clamp) / 2) * 2;
            }
            physX = Math.Max(bounds.Left, Math.Min(physX, bounds.Right - physW));
            physY = Math.Max(bounds.Top, Math.Min(physY, bounds.Bottom - physH));
        }
        catch { }

        SetMainWindowSize(hwnd, physX, physY, physW, physH);
        return new Size(physW, physH);
    }

    public static bool SelectRibbonTab(IntPtr mainHwnd, string tabName)
    {
        try
        {
            var win = AutomationElement.FromHandle(mainHwnd);
            if (win == null) return false;
            var cond = new AndCondition(
                new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.TabItem),
                new PropertyCondition(AutomationElement.NameProperty, tabName));
            var tab = win.FindFirst(TreeScope.Descendants, cond);
            if (tab == null) return false;
            var pat = (SelectionItemPattern)tab.GetCurrentPattern(SelectionItemPattern.Pattern);
            pat.Select();
            return true;
        }
        catch
        {
            return false;
        }
    }

    public static bool SetRibbonSplitButtonExpanded(IntPtr mainHwnd, string name, bool expanded)
    {
        try
        {
            var window = AutomationElement.FromHandle(mainHwnd);
            var selector = new AndCondition(
                new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.SplitButton),
                new PropertyCondition(AutomationElement.NameProperty, name));
            var button = window.FindFirst(TreeScope.Descendants, selector);
            object pattern;
            if (button == null || !button.TryGetCurrentPattern(ExpandCollapsePattern.Pattern, out pattern))
                return false;

            var menu = (ExpandCollapsePattern)pattern;
            if (expanded) menu.Expand();
            else menu.Collapse();
            return true;
        }
        catch { return false; }
    }

    public static Point FindControlRelativeCenter(IntPtr mainHwnd, params string[] names)
    {
        RECT mr;
        GetWindowRect(mainHwnd, out mr);
        try
        {
            var win = AutomationElement.FromHandle(mainHwnd);
            if (win == null) return new Point((mr.R - mr.L) / 2, 160);
            foreach (var name in names)
            {
                if (string.IsNullOrEmpty(name)) continue;
                var el = win.FindFirst(TreeScope.Descendants, new PropertyCondition(AutomationElement.NameProperty, name));
                if (el != null)
                {
                    var br = el.Current.BoundingRectangle;
                    if (!br.IsEmpty && br.Width > 0 && br.Height > 0)
                    {
                        int rx = (int)(br.Left + br.Width * 0.5) - mr.L;
                        int ry = (int)(br.Top + br.Height * 0.5) - mr.T;
                        return new Point(Math.Max(20, rx), Math.Max(20, ry));
                    }
                }
            }
        }
        catch { }
        return new Point(160, 160);
    }

    public static void SanitizeTitleBar(Bitmap bmp)
    {
        SanitizeTitleBar(bmp, GetWindowDpiScale(IntPtr.Zero));
    }

    public static void SanitizeTitleBar(Bitmap bmp, double dpiScale)
    {
        int w = bmp.Width;
        double s = dpiScale > 0.5 ? dpiScale : 1.0;
        if (w < (int)Math.Round(450 * s) || bmp.Height < (int)Math.Round(60 * s)) return;
        int sampleX = Math.Max(10, w - (int)Math.Round(415 * s));
        int sampleY = Math.Max(4, Math.Min(bmp.Height - 4, (int)Math.Round(20 * s)));
        Color sample = bmp.GetPixel(sampleX, sampleY);
        using (var br = new SolidBrush(sample))
        using (var g = Graphics.FromImage(bmp))
        {
            int boxX = Math.Max(0, w - (int)Math.Round(380 * s));
            int boxRight = Math.Max(boxX, w - (int)Math.Round(150 * s));
            int boxW = Math.Max(1, boxRight - boxX);
            int boxY = Math.Max(2, (int)Math.Round(2 * s));
            int boxH = Math.Max(20, (int)Math.Round(38 * s));
            g.FillRectangle(br, boxX, boxY, boxW, boxH);
        }
    }

    /// <summary>
    /// Fast LockBits conversion of solid dark Mol* WebGL canvas backgrounds (#000..#121212) to transparent RGBA.
    /// </summary>
    public static byte[] ConvertDarkBgToTransparent(byte[] pngBytes)
    {
        return ConvertBackgroundToTransparent(pngBytes, false);
    }

    public static byte[] ConvertSampledBgToTransparent(byte[] pngBytes)
    {
        return ConvertBackgroundToTransparent(pngBytes, true);
    }

    private static byte[] ConvertBackgroundToTransparent(byte[] pngBytes, bool matchCornerSample)
    {
        if (pngBytes == null || pngBytes.Length == 0) return pngBytes;
        using (var msIn = new MemoryStream(pngBytes))
        using (var srcRaw = new Bitmap(msIn))
        using (var bmp = new Bitmap(srcRaw.Width, srcRaw.Height, PixelFormat.Format32bppArgb))
        {
            using (var g = Graphics.FromImage(bmp))
                g.DrawImage(srcRaw, 0, 0, srcRaw.Width, srcRaw.Height);

            var rect = new Rectangle(0, 0, bmp.Width, bmp.Height);
            var data = bmp.LockBits(rect, ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);
            try
            {
                int stride = data.Stride;
                int total = Math.Abs(stride) * bmp.Height;
                var buf = new byte[total];
                Marshal.Copy(data.Scan0, buf, 0, total);

                int sample = matchCornerSample ? 4 : 2;
                int sx = Math.Min(sample, bmp.Width - 1);
                int sy = Math.Min(sample, bmp.Height - 1);
                int tlOff = sy * stride + sx * 4;
                int red = buf[tlOff + 2], green = buf[tlOff + 1], blue = buf[tlOff];
                bool isDarkSolid = buf[tlOff + 2] <= 18 && buf[tlOff + 1] <= 18 && buf[tlOff] <= 18 && buf[tlOff + 3] >= 240;

                if (matchCornerSample || isDarkSolid)
                {
                    for (int y = 0; y < bmp.Height; y++)
                    {
                        int row = y * stride;
                        for (int x = 0; x < bmp.Width; x++)
                        {
                            int off = row + x * 4;
                            bool isBackground = matchCornerSample
                                ? Math.Abs(buf[off + 2] - red) + Math.Abs(buf[off + 1] - green) + Math.Abs(buf[off] - blue) <= 18
                                : buf[off + 2] <= 18 && buf[off + 1] <= 18 && buf[off] <= 18;
                            if (isBackground)
                            {
                                buf[off] = 0;
                                buf[off + 1] = 0;
                                buf[off + 2] = 0;
                                buf[off + 3] = 0;
                            }
                        }
                    }
                    Marshal.Copy(buf, 0, data.Scan0, total);
                }
            }
            finally
            {
                bmp.UnlockBits(data);
            }

            using (var msOut = new MemoryStream())
            {
                bmp.Save(msOut, ImageFormat.Png);
                return msOut.ToArray();
            }
        }
    }

    private static void DrawCursor(Graphics g, int x, int y, float ripple, float scale)
    {
        if (x < 0 || y < 0) return;
        g.SmoothingMode = SmoothingMode.AntiAlias;
        float sc = scale > 0.25f ? scale : 1.0f;

        if (ripple > 0f && ripple <= 1f)
        {
            float r = (12f + ripple * 34f) * sc;
            int alpha = (int)(220 * (1f - ripple));
            using (var pen = new Pen(Color.FromArgb(alpha, 16, 185, 129), Math.Max(1.5f, 4f * sc)))
            {
                g.DrawEllipse(pen, x - r, y - r, r * 2f, r * 2f);
            }
        }

        PointF[] pts = new[]
        {
            new PointF(x, y),
            new PointF(x, y + 34f * sc),
            new PointF(x + 9f * sc, y + 26f * sc),
            new PointF(x + 17f * sc, y + 40f * sc),
            new PointF(x + 23f * sc, y + 37f * sc),
            new PointF(x + 15f * sc, y + 23f * sc),
            new PointF(x + 26f * sc, y + 23f * sc)
        };
        using (var shadow = new SolidBrush(Color.FromArgb(90, 0, 0, 0)))
        {
            float sh = Math.Max(1f, 2f * sc);
            g.TranslateTransform(sh, sh);
            g.FillPolygon(shadow, pts);
            g.ResetTransform();
        }
        using (var fill = new SolidBrush(Color.FromArgb(255, 15, 23, 42)))
        using (var border = new Pen(Color.White, Math.Max(1.2f, 2.5f * sc)))
        {
            g.FillPolygon(fill, pts);
            g.DrawPolygon(border, pts);
        }
    }

    private static bool IsOfficePopupClass(string cls)
    {
        return cls.StartsWith("Net UI", StringComparison.OrdinalIgnoreCase) ||
               cls.IndexOf("MsoCommandBar", StringComparison.OrdinalIgnoreCase) >= 0 ||
               cls == "#32768";
    }

    private static int MinimumOfficeMenuHeight(IntPtr mainHwnd)
    {
        // A ribbon dropdown can contain a single command.
        return (int)Math.Ceiling(20 * GetWindowDpiScale(mainHwnd));
    }

    private static bool IsCapturableChildWindow(IntPtr h, IntPtr mainHwnd, uint officePid, uint runnerPid)
    {
        if (h == mainHwnd || !IsWindowVisible(h)) return false;
        uint p;
        GetWindowThreadProcessId(h, out p);
        if (p != officePid && p != runnerPid) return false;

        var clsSb = new StringBuilder(128);
        GetClassName(h, clsSb, 128);
        string cls = clsSb.ToString();
        if (cls.Contains("InputIndicator") || cls.Contains("IME") || cls.Contains("Tooltip") ||
            cls.Contains("MSCTFIME") || cls.Contains("ConsoleWindowClass") || cls.Contains("PseudoConsole"))
            return false;

        var titleSb = new StringBuilder(256);
        GetWindowText(h, titleSb, 256);
        string title = titleSb.ToString();

        // Skip borderless WinForms FloatingToast banners from polluting Office screenshots/videos
        if (cls.IndexOf("WindowsForms10", StringComparison.OrdinalIgnoreCase) >= 0 && string.IsNullOrWhiteSpace(title))
            return false;

        // Only include runner-owned windows if they are our actual add-in UI dialogs/viewers
        if (p == runnerPid && p != officePid)
        {
            if (title.IndexOf("Ketcher", StringComparison.OrdinalIgnoreCase) < 0 &&
                title.IndexOf("Mol*", StringComparison.OrdinalIgnoreCase) < 0 &&
                title.IndexOf("Molecule Info", StringComparison.OrdinalIgnoreCase) < 0 &&
                title.IndexOf("func_SMILES2IMG", StringComparison.OrdinalIgnoreCase) < 0 &&
                title.IndexOf("Diagnostics", StringComparison.OrdinalIgnoreCase) < 0 &&
                title.IndexOf("Style Editor", StringComparison.OrdinalIgnoreCase) < 0)
            {
                return false;
            }
        }

        RECT r;
        if (!GetWindowRect(h, out r)) return false;
        int w = r.R - r.L, ht = r.B - r.T;
        int minHeight = p == officePid && IsOfficePopupClass(cls) ? MinimumOfficeMenuHeight(mainHwnd) : 80;
        return w >= 120 && ht >= minHeight;
    }

    public static void CaptureCompositeFrame(
        IntPtr mainHwnd,
        uint officePid,
        uint runnerPid,
        int cursorX,
        int cursorY,
        float ripple,
        string outPngPath)
    {
        RECT mr;
        if (!GetWindowRect(mainHwnd, out mr)) return;
        int mw = ((mr.R - mr.L) / 2) * 2;
        int mh = ((mr.B - mr.T) / 2) * 2;
        if (mw <= 0 || mh <= 0) return;

        double dpiScale = GetWindowDpiScale(mainHwnd);
        bool mainOk;
        using (var bmp = PrintWindowToBitmap(mainHwnd, mw, mh, 2, out mainOk))
        using (var g = Graphics.FromImage(bmp))
        {
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            SanitizeTitleBar(bmp, dpiScale);

            var overlays = new List<IntPtr>();
            EnumWindows((h, _) =>
            {
                if (IsCapturableChildWindow(h, mainHwnd, officePid, runnerPid))
                    overlays.Add(h);
                return true;
            }, IntPtr.Zero);

            for (int i = overlays.Count - 1; i >= 0; i--)
            {
                IntPtr oh = overlays[i];
                RECT or;
                GetWindowRect(oh, out or);
                int ow = or.R - or.L, ohh = or.B - or.T;
                if (ow <= 0 || ohh <= 0) continue;

                bool overlayOk;
                using (var obmp = PrintWindowToBitmap(oh, ow, ohh, 2, out overlayOk))
                {
                    int drawW = ow, drawH = ohh;
                    int drawX = or.L - mr.L;
                    int drawY = or.T - mr.T;

                    if (drawW > mw - 60 || drawH > mh - 60)
                    {
                        double scale = Math.Min((mw - 80.0) / drawW, (mh - 80.0) / drawH);
                        drawW = (int)(drawW * scale);
                        drawH = (int)(drawH * scale);
                        drawX = (mw - drawW) / 2;
                        drawY = (mh - drawH) / 2;
                    }
                    else if (drawX < 0 || drawY < 0 || drawX + drawW > mw || drawY + drawH > mh)
                    {
                        drawX = Math.Max(20, Math.Min(drawX, mw - drawW - 20));
                        drawY = Math.Max(20, Math.Min(drawY, mh - drawH - 20));
                    }

                    using (var sh = new SolidBrush(Color.FromArgb(65, 15, 23, 42)))
                        g.FillRectangle(sh, drawX + 6, drawY + 8, drawW, drawH);
                    g.DrawImage(obmp, drawX, drawY, drawW, drawH);
                }
            }

            float cursorScale = Math.Max(0.45f, (float)(dpiScale / 2.25));
            DrawCursor(g, cursorX, cursorY, ripple, cursorScale);

            var dir = Path.GetDirectoryName(outPngPath);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
            bmp.Save(outPngPath, ImageFormat.Png);
        }
    }

    private static byte[] CopyBitmapBgraBytes(Bitmap bmp, out int stride)
    {
        var rect = new Rectangle(0, 0, bmp.Width, bmp.Height);
        var data = bmp.LockBits(rect, ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
        try
        {
            stride = data.Stride;
            int total = Math.Abs(stride) * bmp.Height;
            var buf = new byte[total];
            Marshal.Copy(data.Scan0, buf, 0, total);
            return buf;
        }
        finally
        {
            bmp.UnlockBits(data);
        }
    }

    public static void VerifyImageDiverse(string path, int minW, int minH)
    {
        using (var bmp = new Bitmap(path))
        {
            if (bmp.Width < minW || bmp.Height < minH)
                throw new InvalidOperationException("Captured image too small: " + path + " (" + bmp.Width + "x" + bmp.Height + ")");

            int stride;
            var buf = CopyBitmapBgraBytes(bmp, out stride);
            var colors = new HashSet<int>();
            int sx = Math.Max(1, bmp.Width / 40);
            int sy = Math.Max(1, bmp.Height / 40);
            for (int y = 0; y < bmp.Height; y += sy)
            {
                int row = y * stride;
                for (int x = 0; x < bmp.Width; x += sx)
                {
                    int off = row + x * 4;
                    int argb = (buf[off + 3] << 24) | (buf[off + 2] << 16) | (buf[off + 1] << 8) | buf[off];
                    colors.Add(argb);
                }
            }
            if (colors.Count < 8)
                throw new InvalidOperationException("Captured image appears blank/uniform (" + colors.Count + " colors): " + path);
        }
    }

    private static bool IsOverlayRendered(IntPtr oh, string titleSub)
    {
        bool isKetcher = !string.IsNullOrEmpty(titleSub) && titleSub.IndexOf("Ketcher", StringComparison.OrdinalIgnoreCase) >= 0;
        bool isMolstar = !string.IsNullOrEmpty(titleSub) && titleSub.IndexOf("Mol*", StringComparison.OrdinalIgnoreCase) >= 0;
        if (!isKetcher && !isMolstar) return true;

        RECT r;
        if (!GetWindowRect(oh, out r)) return false;
        int w = r.R - r.L, ht = r.B - r.T;
        if (w < 200 || ht < 200) return false;

        try
        {
            bool pwOk;
            using (var bmp = PrintWindowToBitmap(oh, w, ht, 2, out pwOk))
            {
                if (!pwOk) return false;
                int stride;
                var buf = CopyBitmapBgraBytes(bmp, out stride);

                if (isKetcher)
                {
                    int brightWhite = 0;
                    int darkInk = 0;
                    for (int iy = 0; iy < 36; iy++)
                    {
                        int py = Math.Min(ht - 1, (int)(ht * (0.20 + 0.60 * iy / 35.0)));
                        int row = py * stride;
                        for (int ix = 0; ix < 36; ix++)
                        {
                            int px = Math.Min(w - 1, (int)(w * (0.16 + 0.68 * ix / 35.0)));
                            int off = row + px * 4;
                            byte b = buf[off], g = buf[off + 1], red = buf[off + 2];
                            if (red >= 245 && g >= 245 && b >= 245) brightWhite++;
                            int mn = Math.Min(red, Math.Min(g, b));
                            if (mn < 195) darkInk++;
                        }
                    }
                    return brightWhite >= 200 && darkInk >= 3;
                }
                else
                {
                    var quantized = new HashSet<int>();
                    int vivid = 0;
                    for (int iy = 0; iy < 14; iy++)
                    {
                        int py = Math.Min(ht - 1, (int)(ht * (0.20 + 0.65 * iy / 13.0)));
                        int row = py * stride;
                        for (int ix = 0; ix < 14; ix++)
                        {
                            int px = Math.Min(w - 1, (int)(w * (0.15 + 0.55 * ix / 13.0)));
                            int off = row + px * 4;
                            byte b = buf[off], g = buf[off + 1], red = buf[off + 2];
                            quantized.Add(((red >> 4) << 8) | ((g >> 4) << 4) | (b >> 4));
                            if (Math.Max(red, Math.Max(g, b)) - Math.Min(red, Math.Min(g, b)) > 20)
                                vivid++;
                        }
                    }
                    return quantized.Count >= 8 && vivid >= 2;
                }
            }
        }
        catch
        {
            return true;
        }
    }

    public sealed class ModalSnapRecorder : IDisposable
    {
        private readonly ManualResetEventSlim _done = new ManualResetEventSlim(true);
        private volatile bool _recording;
        public int LastFrameIndex { get; private set; }
        public int LastActiveShotFrameIndex { get; private set; }

        public void Start(
            IntPtr mainHwnd,
            uint officePid,
            uint runnerPid,
            string framesDir,
            int startIndex,
            string autoCloseTitleSubstring,
            int holdMsBeforeClose)
        {
            _done.Wait(2500);
            _recording = true;
            _done.Reset();
            LastFrameIndex = startIndex;
            LastActiveShotFrameIndex = 0;

            ThreadPool.QueueUserWorkItem(_ =>
            {
                int idx = startIndex;
                int firstActiveIdx = 0;
                bool closed = false;
                bool readyToCount = false;
                var sw = Stopwatch.StartNew();
                IntPtr detectedHwnd = IntPtr.Zero;
                var detectedSw = new Stopwatch();
                try
                {
                    while (_recording && sw.ElapsedMilliseconds < 32000)
                    {
                        if (detectedHwnd == IntPtr.Zero && !string.IsNullOrEmpty(autoCloseTitleSubstring))
                        {
                            EnumWindows((h, __) =>
                            {
                                if (!IsCapturableChildWindow(h, mainHwnd, officePid, runnerPid)) return true;
                                var sb = new StringBuilder(256);
                                GetWindowText(h, sb, 256);
                                if (sb.ToString().IndexOf(autoCloseTitleSubstring, StringComparison.OrdinalIgnoreCase) >= 0)
                                {
                                    detectedHwnd = h;
                                    detectedSw.Start();
                                    return false;
                                }
                                return true;
                            }, IntPtr.Zero);
                        }

                        if (detectedHwnd != IntPtr.Zero)
                        {
                            if (!readyToCount)
                            {
                                if (IsOverlayRendered(detectedHwnd, autoCloseTitleSubstring) || detectedSw.ElapsedMilliseconds >= 13000)
                                {
                                    readyToCount = true;
                                    detectedSw.Restart();
                                }
                            }

                            if (readyToCount)
                            {
                                idx++;
                                string firstPath = Path.Combine(framesDir, string.Format("f_{0:D4}.png", idx));
                                CaptureCompositeFrame(mainHwnd, officePid, runnerPid, -1, -1, 0f, firstPath);
                                int capturedIdx = idx;
                                for (int dup = 0; dup < 2; dup++)
                                {
                                    idx++;
                                    File.Copy(firstPath, Path.Combine(framesDir, string.Format("f_{0:D4}.png", idx)), true);
                                }
                                LastFrameIndex = idx;
                                if (firstActiveIdx == 0) firstActiveIdx = capturedIdx;
                                if (!closed)
                                {
                                    LastActiveShotFrameIndex = firstActiveIdx + Math.Max(0, ((capturedIdx - firstActiveIdx) * 2) / 3);
                                }

                                if (!closed && detectedSw.ElapsedMilliseconds >= holdMsBeforeClose)
                                {
                                    closed = true;
                                    PostMessage(detectedHwnd, 0x0010, IntPtr.Zero, IntPtr.Zero); // WM_CLOSE
                                }
                            }
                        }
                        Thread.Sleep(85);
                    }
                }
                finally
                {
                    LastFrameIndex = idx;
                    _done.Set();
                }
            });
        }

        public int Stop()
        {
            _recording = false;
            _done.Wait(2500);
            return LastFrameIndex;
        }

        public void Dispose()
        {
            Stop();
            _done.Dispose();
        }
    }

    private static ModalSnapRecorder _activeRecorder;
    public static int LastModalFrameIndex = 0;
    public static int LastActiveModalShotFrameIndex = 0;

    public static void StartModalSnapLoop(
        IntPtr mainHwnd,
        uint officePid,
        uint runnerPid,
        string framesDir,
        int startIndex,
        string autoCloseTitleSubstring,
        int holdMsBeforeClose)
    {
        if (_activeRecorder != null)
        {
            _activeRecorder.Dispose();
            _activeRecorder = null;
        }
        LastModalFrameIndex = startIndex;
        LastActiveModalShotFrameIndex = 0;
        _activeRecorder = new ModalSnapRecorder();
        _activeRecorder.Start(mainHwnd, officePid, runnerPid, framesDir, startIndex, autoCloseTitleSubstring, holdMsBeforeClose);
    }

    public static int StopModalSnapLoop()
    {
        if (_activeRecorder == null) return LastModalFrameIndex;
        try
        {
            LastModalFrameIndex = _activeRecorder.Stop();
            LastActiveModalShotFrameIndex = _activeRecorder.LastActiveShotFrameIndex;
            return LastModalFrameIndex;
        }
        finally
        {
            _activeRecorder.Dispose();
            _activeRecorder = null;
        }
    }

    public static IntPtr FindChildWindowByTitle(IntPtr mainHwnd, uint officePid, string titleSub)
    {
        IntPtr found = IntPtr.Zero;
        EnumWindows((h, _) =>
        {
            if (h == mainHwnd || !IsWindowVisible(h)) return true;
            uint p;
            GetWindowThreadProcessId(h, out p);
            if (p != officePid) return true;
            var clsSb = new StringBuilder(128);
            GetClassName(h, clsSb, 128);
            string cls = clsSb.ToString();
            if (cls.Contains("InputIndicator") || cls.Contains("IME") || cls.Contains("Tooltip") || cls.Contains("MSCTFIME"))
                return true;
            var sb = new StringBuilder(256);
            GetWindowText(h, sb, 256);
            string title = sb.ToString();
            if (string.IsNullOrWhiteSpace(title)) return true;
            if (string.IsNullOrEmpty(titleSub) || title.IndexOf(titleSub, StringComparison.OrdinalIgnoreCase) >= 0)
            {
                found = h;
                return false;
            }
            return true;
        }, IntPtr.Zero);
        return found;
    }

    public static void PositionChildWindowRelative(IntPtr mainHwnd, IntPtr childHwnd, int relX, int relY, int w, int h)
    {
        if (mainHwnd == IntPtr.Zero || childHwnd == IntPtr.Zero) return;
        RECT mr;
        if (!GetWindowRect(mainHwnd, out mr)) return;
        ShowWindow(childHwnd, 9);
        SetWindowPos(childHwnd, IntPtr.Zero, mr.L + relX, mr.T + relY, w, h, 0x0040);
    }

    public static void CloseWindow(IntPtr hwnd)
    {
        if (hwnd != IntPtr.Zero) PostMessage(hwnd, 0x0010, IntPtr.Zero, IntPtr.Zero);
    }

    public static bool DismissUiaButton(IntPtr mainHwnd, uint officePid, string buttonName)
    {
        try
        {
            var targets = new List<IntPtr>();
            if (mainHwnd != IntPtr.Zero) targets.Add(mainHwnd);
            EnumWindows((h, _) =>
            {
                if (!IsWindowVisible(h)) return true;
                uint p;
                GetWindowThreadProcessId(h, out p);
                if (p == officePid && h != mainHwnd) targets.Add(h);
                return true;
            }, IntPtr.Zero);

            var cond = new AndCondition(
                new PropertyCondition(AutomationElement.ControlTypeProperty, ControlType.Button),
                new PropertyCondition(AutomationElement.NameProperty, buttonName));
            foreach (var h in targets)
            {
                try
                {
                    var root = AutomationElement.FromHandle(h);
                    if (root == null) continue;
                    var btn = root.FindFirst(TreeScope.Descendants, cond);
                    if (btn != null)
                    {
                        var inv = (InvokePattern)btn.GetCurrentPattern(InvokePattern.Pattern);
                        inv.Invoke();
                        return true;
                    }
                }
                catch { }
            }
        }
        catch { }
        return false;
    }

    public static void RightClickScreen(int screenX, int screenY)
    {
        SetCursorPos(screenX, screenY);
        var inputs = new INPUT[2];
        inputs[0] = new INPUT { type = 0, mi = new MOUSEINPUT { dwFlags = 0x0008 } }; // RIGHTDOWN
        inputs[1] = new INPUT { type = 0, mi = new MOUSEINPUT { dwFlags = 0x0010 } }; // RIGHTUP
        SendInput(2, inputs, Marshal.SizeOf(typeof(INPUT)));
    }

    public static IntPtr FindChildByClassPrefix(IntPtr parent, string prefix)
    {
        IntPtr found = IntPtr.Zero;
        EnumChildWindows(parent, (h, _) =>
        {
            if (!IsWindowVisible(h)) return true;
            var sb = new StringBuilder(128);
            GetClassName(h, sb, 128);
            if (sb.ToString().StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
            {
                found = h;
                return false;
            }
            return true;
        }, IntPtr.Zero);
        return found;
    }

    public static int CaptureWithPopups(IntPtr mainHwnd, uint pid, string[] outPaths)
    {
        RECT mr;
        GetWindowRect(mainHwnd, out mr);
        int mw = ((mr.R - mr.L) / 2) * 2;
        int mh = ((mr.B - mr.T) / 2) * 2;
        if (mw <= 0 || mh <= 0) return 0;

        var wins = new List<IntPtr>();
        EnumWindows((h, _) =>
        {
            if (h == mainHwnd || !IsWindowVisible(h)) return true;
            uint p;
            GetWindowThreadProcessId(h, out p);
            if (p == pid) wins.Add(h);
            return true;
        }, IntPtr.Zero);

        var popupItems = new List<Tuple<IntPtr, RECT>>();
        int outW = mw;
        int outH = mh;
        int minHeight = MinimumOfficeMenuHeight(mainHwnd);
        for (int i = wins.Count - 1; i >= 0; i--)
        {
            var sb = new StringBuilder(128);
            GetClassName(wins[i], sb, 128);
            if (!IsOfficePopupClass(sb.ToString())) continue;

            RECT pr;
            GetWindowRect(wins[i], out pr);
            int pw = pr.R - pr.L, ph = pr.B - pr.T;
            if (pw < 80 || ph < minHeight) continue;

            popupItems.Add(Tuple.Create(wins[i], pr));
            outW = Math.Max(outW, (((pr.R - mr.L) + 28) / 2) * 2);
            outH = Math.Max(outH, (((pr.B - mr.T) + 28) / 2) * 2);
        }

        int popupCount = popupItems.Count;
        // A cascading menu can extend beyond the Office window. Keep the popup visible
        // and pad the composition to 3:2 without scaling either the host or the menu.
        int units = Math.Max((outW + 5) / 6, (outH + 3) / 4);
        int frameWidth = units * 6;
        int frameHeight = units * 4;
        int originX = (frameWidth - outW) / 2;
        int originY = (frameHeight - outH) / 2;
        using (var bmp = new Bitmap(frameWidth, frameHeight))
        using (var g = Graphics.FromImage(bmp))
        {
            g.Clear(Color.FromArgb(38, 38, 38));
            bool mainOk;
            using (var mainBmp = PrintWindowToBitmap(mainHwnd, mw, mh, 2, out mainOk))
            {
                SanitizeTitleBar(mainBmp, GetWindowDpiScale(mainHwnd));
                g.DrawImage(mainBmp, originX, originY, mw, mh);
            }

            foreach (var item in popupItems)
            {
                IntPtr phwnd = item.Item1;
                RECT pr = item.Item2;
                int pw = pr.R - pr.L, ph = pr.B - pr.T;
                bool popOk;
                using (var pbmp = PrintWindowToBitmap(phwnd, pw, ph, 2, out popOk))
                    g.DrawImage(pbmp, originX + pr.L - mr.L, originY + pr.T - mr.T, pw, ph);
            }

            foreach (var p in outPaths)
            {
                var dir = Path.GetDirectoryName(p);
                if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
                bmp.Save(p, ImageFormat.Png);
            }
        }
        return popupCount;
    }
}
