using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using Smiles2Img.Rendering;
using Smiles2Img.UI;

namespace Smiles2Img.Office.Com;

/// <summary>
/// Converts 32-bit premultiplied ARGB GDI+ bitmaps into COM IPictureDisp objects via
/// Win32 CreateDIBSection + OleCreatePictureIndirect so Office 2010-365 Ribbons
/// (Excel, Word, PowerPoint) render crisp alpha-blended custom icons on both x64 and x86
/// without requiring a stdole PIA reference.
/// </summary>
public static class RibbonPictureHelper
{
    private const uint BI_RGB = 0;
    private const uint DIB_RGB_COLORS = 0;
    private const int PICTYPE_BITMAP = 1;

    private static readonly Guid IidIPictureDisp = new("7BF80980-BF32-101A-8BBB-00AA00300CAB");

    [StructLayout(LayoutKind.Sequential)]
    private struct BITMAPINFOHEADER
    {
        public uint biSize;
        public int biWidth;
        public int biHeight;
        public ushort biPlanes;
        public ushort biBitCount;
        public uint biCompression;
        public uint biSizeImage;
        public int biXPelsPerMeter;
        public int biYPelsPerMeter;
        public uint biClrUsed;
        public uint biClrImportant;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct BitmapPictDesc
    {
        public int cbSizeOfStruct;
        public int picType;
        public IntPtr hbitmap;
        public IntPtr hpal;
    }

    [DllImport("gdi32.dll", SetLastError = true)]
    private static extern IntPtr CreateDIBSection(
        IntPtr hdc,
        ref BITMAPINFOHEADER pbmi,
        uint usage,
        out IntPtr ppvBits,
        IntPtr hSection,
        uint offset);

    [DllImport("gdi32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool DeleteObject(IntPtr hObject);

    [DllImport("oleaut32.dll", PreserveSig = false)]
    private static extern void OleCreatePictureIndirect(
        ref BitmapPictDesc lpPictDesc,
        ref Guid riid,
        [MarshalAs(UnmanagedType.Bool)] bool fOwn,
        [MarshalAs(UnmanagedType.IDispatch)] out object ppvObj);

    /// <summary>
    /// Creates an OLE IPictureDisp backed by a 32-bit premultiplied BGRA DIB section.
    /// Ownership of the HBITMAP transfers to the returned COM object on success.
    /// </summary>
    public static object? CreatePictureDisp(Bitmap? source)
    {
        if (source == null || source.Width <= 0 || source.Height <= 0)
            return null;

        Bitmap? ownedPArgb = null;
        try
        {
            Bitmap bmp;
            if (source.PixelFormat == PixelFormat.Format32bppPArgb)
            {
                bmp = source;
            }
            else
            {
                ownedPArgb = new Bitmap(source.Width, source.Height, PixelFormat.Format32bppPArgb);
                using (var g = Graphics.FromImage(ownedPArgb))
                {
                    g.Clear(Color.Transparent);
                    g.DrawImageUnscaled(source, 0, 0);
                }
                bmp = ownedPArgb;
            }

            int width = bmp.Width;
            int height = bmp.Height;

            var bmi = new BITMAPINFOHEADER
            {
                biSize = (uint)Marshal.SizeOf(typeof(BITMAPINFOHEADER)),
                biWidth = width,
                biHeight = height, // bottom-up DIB expected by OLE IPicture / Office Mso.dll
                biPlanes = 1,
                biBitCount = 32,
                biCompression = BI_RGB,
                biSizeImage = (uint)(width * height * 4)
            };

            IntPtr hBitmap = CreateDIBSection(IntPtr.Zero, ref bmi, DIB_RGB_COLORS, out IntPtr bitsPtr, IntPtr.Zero, 0);
            if (hBitmap == IntPtr.Zero || bitsPtr == IntPtr.Zero)
            {
                if (hBitmap != IntPtr.Zero) DeleteObject(hBitmap);
                return null;
            }

            try
            {
                var rect = new Rectangle(0, 0, width, height);
                BitmapData data = bmp.LockBits(rect, ImageLockMode.ReadOnly, PixelFormat.Format32bppPArgb);
                try
                {
                    int rowBytes = width * 4;
                    byte[] rowBuf = new byte[rowBytes];
                    for (int y = 0; y < height; y++)
                    {
                        // Source scanline y (top-down) -> destination bottom-up scanline (height - 1 - y)
                        IntPtr srcRow = IntPtr.Add(data.Scan0, y * data.Stride);
                        IntPtr dstRow = IntPtr.Add(bitsPtr, (height - 1 - y) * rowBytes);
                        Marshal.Copy(srcRow, rowBuf, 0, rowBytes);
                        Marshal.Copy(rowBuf, 0, dstRow, rowBytes);
                    }
                }
                finally
                {
                    bmp.UnlockBits(data);
                }

                var desc = new BitmapPictDesc
                {
                    cbSizeOfStruct = Marshal.SizeOf(typeof(BitmapPictDesc)),
                    picType = PICTYPE_BITMAP,
                    hbitmap = hBitmap,
                    hpal = IntPtr.Zero
                };
                Guid iid = IidIPictureDisp;
                OleCreatePictureIndirect(ref desc, ref iid, true, out object pictureDisp);
                hBitmap = IntPtr.Zero; // Ownership transferred to OLE IPictureDisp
                return pictureDisp;
            }
            finally
            {
                if (hBitmap != IntPtr.Zero)
                    DeleteObject(hBitmap);
            }
        }
        catch
        {
            return null;
        }
        finally
        {
            ownedPArgb?.Dispose();
        }
    }

    public static bool TryResolveStylePresetId(string? controlTag, string? controlId, out StylePresetId preset)
    {
        if (!string.IsNullOrWhiteSpace(controlTag))
        {
            switch (controlTag!.Trim().ToLowerInvariant())
            {
                case "standard": preset = StylePresetId.Default; return true;
                case "acs": preset = StylePresetId.Acs; return true;
                case "acs-color": preset = StylePresetId.AcsColor; return true;
                case "patent": preset = StylePresetId.Patent; return true;
                case "textbook": preset = StylePresetId.Textbook; return true;
                case "expanded": preset = StylePresetId.Expanded; return true;
                case "slide": preset = StylePresetId.Slide; return true;
                case "dark": preset = StylePresetId.Dark; return true;
                case "dark-mono": preset = StylePresetId.DarkMono; return true;
            }
        }

        if (!string.IsNullOrWhiteSpace(controlId))
        {
            var id = controlId!.Trim();
            if (id.EndsWith("StylePresetStandard", StringComparison.OrdinalIgnoreCase)) { preset = StylePresetId.Default; return true; }
            if (id.EndsWith("StylePresetAcsColor", StringComparison.OrdinalIgnoreCase)) { preset = StylePresetId.AcsColor; return true; }
            if (id.EndsWith("StylePresetAcs", StringComparison.OrdinalIgnoreCase)) { preset = StylePresetId.Acs; return true; }
            if (id.EndsWith("StylePresetPatent", StringComparison.OrdinalIgnoreCase)) { preset = StylePresetId.Patent; return true; }
            if (id.EndsWith("StylePresetTextbook", StringComparison.OrdinalIgnoreCase)) { preset = StylePresetId.Textbook; return true; }
            if (id.EndsWith("StylePresetExpanded", StringComparison.OrdinalIgnoreCase)) { preset = StylePresetId.Expanded; return true; }
            if (id.EndsWith("StylePresetSlide", StringComparison.OrdinalIgnoreCase)) { preset = StylePresetId.Slide; return true; }
            if (id.EndsWith("StylePresetDarkMono", StringComparison.OrdinalIgnoreCase)) { preset = StylePresetId.DarkMono; return true; }
            if (id.EndsWith("StylePresetDark", StringComparison.OrdinalIgnoreCase)) { preset = StylePresetId.Dark; return true; }
        }

        preset = StylePresetId.Default;
        return false;
    }

    /// <summary>
    /// Shared Ribbon getImage callback helper for the 9 quick Style Preset buttons across Excel, Word, and PowerPoint.
    /// Renders a crisp DPI-matched 32-bit vector icon and wraps it as an OLE IPictureDisp.
    /// </summary>
    public static object? GetStylePresetPicture(string? controlTag, string? controlId)
    {
        if (!TryResolveStylePresetId(controlTag, controlId, out var preset))
            return null;

        float dpiScale = DialogHelper.GetDpiScale(null);
        int iconPx = Math.Max(16, (int)Math.Round(16f * dpiScale));
        using var bmp = UiIcons.CreateStylePresetRibbonBitmap(preset, iconPx);
        return CreatePictureDisp(bmp);
    }

    public static bool TryResolveStructureRibbonIcon(
        string? controlTag,
        string? controlId,
        out UiIcons.StructureRibbonIconKind kind,
        out int logicalSize)
    {
        if (!string.IsNullOrWhiteSpace(controlTag))
        {
            switch (controlTag!.Trim().ToLowerInvariant())
            {
                case "struct-incell-32": kind = UiIcons.StructureRibbonIconKind.InCell; logicalSize = 32; return true;
                case "struct-incell-16": kind = UiIcons.StructureRibbonIconKind.InCell; logicalSize = 16; return true;
                case "struct-float-32": kind = UiIcons.StructureRibbonIconKind.Float2D; logicalSize = 32; return true;
                case "struct-float-16": kind = UiIcons.StructureRibbonIconKind.Float2D; logicalSize = 16; return true;
                case "struct-menu-16": kind = UiIcons.StructureRibbonIconKind.ChemicalMenu; logicalSize = 16; return true;
                case "style-customize-32": kind = UiIcons.StructureRibbonIconKind.StyleCustomize; logicalSize = 32; return true;
                case "style-customize-16": kind = UiIcons.StructureRibbonIconKind.StyleCustomize; logicalSize = 16; return true;
            }
        }

        if (!string.IsNullOrWhiteSpace(controlId))
        {
            var id = controlId!.Trim();
            if (id.EndsWith("OpenStyleEditor", StringComparison.OrdinalIgnoreCase))
            {
                kind = UiIcons.StructureRibbonIconKind.StyleCustomize; logicalSize = 32; return true;
            }
            if (id.IndexOf("EditStyle", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                kind = UiIcons.StructureRibbonIconKind.StyleCustomize; logicalSize = 16; return true;
            }
            if (id.Equals("btnInsertCellFormula", StringComparison.OrdinalIgnoreCase))
            {
                kind = UiIcons.StructureRibbonIconKind.InCell; logicalSize = 32; return true;
            }
            if (id.Equals("btnInsertFloating2D", StringComparison.OrdinalIgnoreCase) ||
                id.Equals("btnInsertMolecule", StringComparison.OrdinalIgnoreCase))
            {
                kind = UiIcons.StructureRibbonIconKind.Float2D; logicalSize = 32; return true;
            }
            if (id.StartsWith("menuContext", StringComparison.OrdinalIgnoreCase))
            {
                kind = UiIcons.StructureRibbonIconKind.ChemicalMenu; logicalSize = 16; return true;
            }
            if (id.EndsWith("InsertFloating2D", StringComparison.OrdinalIgnoreCase) ||
                id.EndsWith("Insert", StringComparison.OrdinalIgnoreCase))
            {
                kind = UiIcons.StructureRibbonIconKind.Float2D; logicalSize = 16; return true;
            }
            if (id.EndsWith("InsertMolecule", StringComparison.OrdinalIgnoreCase))
            {
                kind = UiIcons.StructureRibbonIconKind.InCell; logicalSize = 16; return true;
            }
        }

        kind = UiIcons.StructureRibbonIconKind.ChemicalMenu;
        logicalSize = 16;
        return false;
    }

    /// <summary>
    /// Shared Ribbon/ContextMenu getImage callback helper for unified custom benzene vector icons
    /// (Insert / Edit In-cell, Insert / Edit Float, Insert / Edit Structure, and Chemical Structure menus)
    /// across Excel, Word, and PowerPoint.
    /// </summary>
    public static object? GetStructureRibbonPicture(string? controlTag, string? controlId)
    {
        if (!TryResolveStructureRibbonIcon(controlTag, controlId, out var kind, out int logicalSize))
            return null;

        float dpiScale = DialogHelper.GetDpiScale(null);
        int iconPx = Math.Max(logicalSize, (int)Math.Round(logicalSize * dpiScale));
        using var bmp = UiIcons.CreateStructureRibbonBitmap(kind, iconPx);
        return CreatePictureDisp(bmp);
    }
}
