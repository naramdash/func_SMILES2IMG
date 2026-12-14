using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Globalization;
using System.Runtime.InteropServices;
using Smiles2Img.Rendering;

namespace Smiles2Img.UI;

/// <summary>
/// Provides high-resolution, vector-rendered WinForms Icons for chemical dialogs,
/// 3D molecular viewers, and Office add-in dialog windows.
/// </summary>
public static class UiIcons
{

    public static Icon? ChemicalIcon => _brandWindowIcon.Value;
    public static Icon? Molstar3DIcon => _molstar3DIcon.Value;
    public static Icon? MoleculeInfoIcon => _moleculeInfoIcon.Value;
    public static Icon? AboutIcon => _brandWindowIcon.Value;

    private static readonly Lazy<Icon?> _brandWindowIcon = new(CreateBrandWindowIcon);
    private static readonly Lazy<Icon?> _molstar3DIcon = new(CreateMolstar3DIcon);
    private static readonly Lazy<Icon?> _moleculeInfoIcon = new(CreateMoleculeInfoIcon);

    private static GraphicsPath CreateRoundedRectPath(RectangleF bounds, float radius)
    {
        float d = radius * 2f;
        var path = new GraphicsPath();
        path.AddArc(bounds.X, bounds.Y, d, d, 180f, 90f);
        path.AddArc(bounds.Right - d, bounds.Y, d, d, 270f, 90f);
        path.AddArc(bounds.Right - d, bounds.Bottom - d, d, d, 0f, 90f);
        path.AddArc(bounds.X, bounds.Bottom - d, d, d, 90f, 90f);
        path.CloseFigure();
        return path;
    }

    private static void DrawHexFBrandMark(Graphics g, float size, Color inkColor, float insetPx = 0f)
    {
        float scale = Math.Max(0.1f, (size - insetPx * 2f) / 64f);
        var state = g.Save();
        try
        {
            g.TranslateTransform(insetPx, insetPx);
            g.ScaleTransform(scale, scale);

            PointF[] hex =
            {
                new(32f, 6f),
                new(54.5f, 19f),
                new(54.5f, 45f),
                new(32f, 58f),
                new(9.5f, 45f),
                new(9.5f, 19f)
            };
            using (var hexPen = new Pen(inkColor, 4.2f) { LineJoin = LineJoin.Round })
            {
                g.DrawPolygon(hexPen, hex);
            }

            g.TranslateTransform(32f, 32f);
            g.ScaleTransform(0.72f, 0.72f);

            using var stemPath = new GraphicsPath();
            stemPath.AddBezier(new PointF(9.6f, -15.4f), new PointF(8.2f, -19.2f), new PointF(3.3f, -19.0f), new PointF(2.0f, -11.5f));
            stemPath.AddLine(new PointF(2.0f, -11.5f), new PointF(-2.0f, 11.5f));
            stemPath.AddBezier(new PointF(-2.0f, 11.5f), new PointF(-3.3f, 19.0f), new PointF(-8.2f, 19.2f), new PointF(-9.6f, 15.4f));

            using (var stemPen = new Pen(inkColor, 4.8f) { StartCap = LineCap.Round, EndCap = LineCap.Round, LineJoin = LineJoin.Round })
            {
                g.DrawPath(stemPen, stemPath);
            }

            using (var crossPen = new Pen(inkColor, 4.0f) { StartCap = LineCap.Round, EndCap = LineCap.Round })
            {
                g.DrawLine(crossPen, -6.0f, -2.6f, 6.8f, -2.6f);
            }

            using var dotBrush = new SolidBrush(inkColor);
            g.FillEllipse(dotBrush, 9.6f - 2.3f, -15.4f - 2.3f, 4.6f, 4.6f);
            g.FillEllipse(dotBrush, -9.6f - 2.3f, 15.4f - 2.3f, 4.6f, 4.6f);
        }
        finally
        {
            g.Restore(state);
        }
    }

    /// <summary>
    /// Renders the 1:1 monochrome Hex-f brand mark onto a transparent bitmap at the requested pixel size.
    /// </summary>
    public static Bitmap CreateAppLogoBitmap(int size = 64)
    {
        int px = Math.Max(16, size);
        var bmp = new Bitmap(px, px, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
        using var g = Graphics.FromImage(bmp);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
        g.Clear(Color.Transparent);
        DrawHexFBrandMark(g, px, Color.FromArgb(17, 17, 17), insetPx: 0f);
        return bmp;
    }

    private static Icon? CreateBrandWindowIcon()
    {
        try
        {
            using var bmp = new Bitmap(32, 32, System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            using var g = Graphics.FromImage(bmp);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.Clear(Color.Transparent);

            using (var bgPath = CreateRoundedRectPath(new RectangleF(1f, 1f, 30f, 30f), 7f))
            using (var bgBrush = new SolidBrush(Color.White))
            using (var rimPen = new Pen(Color.FromArgb(212, 212, 216), 1.0f))
            {
                g.FillPath(bgBrush, bgPath);
                g.DrawPath(rimPen, bgPath);
            }

            DrawHexFBrandMark(g, 32f, Color.FromArgb(17, 17, 17), insetPx: 3f);
            return ConvertBitmapToIcon(bmp);
        }
        catch
        {
            return null;
        }
    }

    private static Icon? CreateMolstar3DIcon()
    {
        try
        {
            using var bmp = new Bitmap(32, 32);
            using var g = Graphics.FromImage(bmp);
            g.SmoothingMode = SmoothingMode.AntiAlias;

            // Outer deep violet-blue background
            using var bgBrush = new SolidBrush(Color.FromArgb(15, 23, 42));
            g.FillEllipse(bgBrush, 1, 1, 30, 30);

            // 3D Isometric Bond Lines
            using var bondPen = new Pen(Color.FromArgb(148, 163, 184), 1.8f);
            PointF center = new(16, 16);
            PointF top = new(16, 5.5f);
            PointF right = new(26, 21.5f);
            PointF left = new(6, 21.5f);

            g.DrawLine(bondPen, center, top);
            g.DrawLine(bondPen, center, right);
            g.DrawLine(bondPen, center, left);

            // Outer 3D bounding triangle bonds
            using var outerPen = new Pen(Color.FromArgb(71, 85, 105), 1.2f) { DashStyle = DashStyle.Dot };
            g.DrawPolygon(outerPen, new[] { top, right, left });

            // 3D Atomic Spheres
            // Top: Violet
            using var violetBrush = new SolidBrush(Color.FromArgb(168, 85, 247));
            g.FillEllipse(violetBrush, top.X - 3.5f, top.Y - 3.5f, 7, 7);

            // Right: Emerald
            using var emeraldBrush = new SolidBrush(Color.FromArgb(16, 185, 129));
            g.FillEllipse(emeraldBrush, right.X - 3.5f, right.Y - 3.5f, 7, 7);

            // Left: Coral/Rose
            using var roseBrush = new SolidBrush(Color.FromArgb(244, 63, 94));
            g.FillEllipse(roseBrush, left.X - 3.5f, left.Y - 3.5f, 7, 7);

            // Center: Cyan / Sky Blue with highlighted core
            using var cyanBrush = new SolidBrush(Color.FromArgb(14, 165, 233));
            g.FillEllipse(cyanBrush, center.X - 4.5f, center.Y - 4.5f, 9, 9);
            using var coreBrush = new SolidBrush(Color.White);
            g.FillEllipse(coreBrush, center.X - 1.5f, center.Y - 2.5f, 3, 3);

            return ConvertBitmapToIcon(bmp);
        }
        catch
        {
            return null;
        }
    }

    private static Icon? CreateMoleculeInfoIcon()
    {
        try
        {
            using var bmp = new Bitmap(32, 32);
            using var g = Graphics.FromImage(bmp);
            g.SmoothingMode = SmoothingMode.AntiAlias;

            // Outer background
            using var bgBrush = new SolidBrush(Color.FromArgb(15, 23, 42));
            g.FillEllipse(bgBrush, 1, 1, 30, 30);

            // Small chemical structure on the left
            using var chemPen = new Pen(Color.FromArgb(56, 189, 248), 1.6f);
            PointF[] hex =
            {
                new(11, 8),
                new(16, 11),
                new(16, 17),
                new(11, 20),
                new(6, 17),
                new(6, 11)
            };
            g.DrawPolygon(chemPen, hex);

            // Atom node
            using var redBrush = new SolidBrush(Color.FromArgb(239, 68, 68));
            g.FillEllipse(redBrush, 9.5f, 6.5f, 3.5f, 3.5f);

            // Properties / Info Lines on the right
            using var linePen1 = new Pen(Color.FromArgb(245, 158, 11), 2.0f);
            using var linePen2 = new Pen(Color.FromArgb(203, 213, 225), 1.8f);
            using var linePen3 = new Pen(Color.FromArgb(148, 163, 184), 1.8f);

            g.DrawLine(linePen1, 19, 10, 26, 10);
            g.DrawLine(linePen2, 19, 15, 26, 15);
            g.DrawLine(linePen3, 19, 20, 24, 20);

            return ConvertBitmapToIcon(bmp);
        }
        catch
        {
            return null;
        }
    }

    [DllImport("user32.dll", SetLastError = true)]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool DestroyIcon(IntPtr hIcon);

    private static Icon? ConvertBitmapToIcon(Bitmap bmp)
    {
        try
        {
            var hIcon = bmp.GetHicon();
            try
            {
                using var temp = Icon.FromHandle(hIcon);
                return (Icon)temp.Clone();
            }
            finally
            {
                DestroyIcon(hIcon);
            }
        }
        catch
        {
            return null;
        }
    }
    private static readonly System.Collections.Concurrent.ConcurrentDictionary<string, Bitmap> _propIconCache = new();

    /// <summary>
    /// Returns a clean, modern, high-DPI aware vector-rendered bitmap icon for each molecule info property row.
    /// </summary>
    public static Bitmap GetPropertyIcon(string propertyName, float dpiScale = 1.0f)
    {
        string key = string.Concat(propertyName, "_", dpiScale.ToString("F2", CultureInfo.InvariantCulture));
        return _propIconCache.GetOrAdd(key, _ => CreatePropertyBitmap(propertyName, dpiScale));
    }

    private static Bitmap CreatePropertyBitmap(string propertyName, float dpiScale)
    {
        int size = Math.Max(18, (int)Math.Round(20 * dpiScale));
        var bmp = new Bitmap(size, size, System.Drawing.Imaging.PixelFormat.Format32bppPArgb);
        using var g = Graphics.FromImage(bmp);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
        g.InterpolationMode = InterpolationMode.HighQualityBicubic;

        float s = size / 20f; // normalize to 20x20 base canvas

        switch (propertyName)
        {
            case "Substance Name":
            {
                // Blue Label Tag with rounded corner and punch hole
                using var brush = new SolidBrush(Color.FromArgb(37, 99, 235));
                using var path = new GraphicsPath();
                path.AddPolygon(new PointF[]
                {
                    new(3 * s, 4 * s),
                    new(11 * s, 4 * s),
                    new(17 * s, 10 * s),
                    new(11 * s, 16 * s),
                    new(3 * s, 16 * s)
                });
                g.FillPath(brush, path);
                using var holeBrush = new SolidBrush(Color.White);
                g.FillEllipse(holeBrush, 5.5f * s, 8.5f * s, 3 * s, 3 * s);
                break;
            }
            case "IUPAC Name":
            {
                // Indigo Official IUPAC Document with text lines
                using var docBrush = new SolidBrush(Color.FromArgb(79, 70, 229));
                g.FillRectangle(docBrush, 4 * s, 3 * s, 12 * s, 14 * s);
                using var whitePen = new Pen(Color.White, 1.2f * s);
                g.DrawLine(whitePen, 6.5f * s, 6.5f * s, 13.5f * s, 6.5f * s);
                g.DrawLine(whitePen, 6.5f * s, 9.5f * s, 13.5f * s, 9.5f * s);
                g.DrawLine(whitePen, 6.5f * s, 12.5f * s, 11f * s, 12.5f * s);
                break;
            }
            case "Chemical Formula":
            {
                // Emerald Atomic Orbital
                using var orbPen = new Pen(Color.FromArgb(16, 185, 129), 1.3f * s);
                g.DrawEllipse(orbPen, 3 * s, 6 * s, 14 * s, 8 * s);
                var state = g.Save();
                g.TranslateTransform(10 * s, 10 * s);
                g.RotateTransform(60);
                g.TranslateTransform(-10 * s, -10 * s);
                g.DrawEllipse(orbPen, 3 * s, 6 * s, 14 * s, 8 * s);
                g.Restore(state);
                using var nucleus = new SolidBrush(Color.FromArgb(5, 150, 105));
                g.FillEllipse(nucleus, 8.5f * s, 8.5f * s, 3 * s, 3 * s);
                break;
            }
            case "Molecular Weight":
            {
                // Amber Precision Balance / Scale
                using var scalePen = new Pen(Color.FromArgb(217, 119, 6), 1.5f * s);
                g.DrawLine(scalePen, 10 * s, 3 * s, 10 * s, 16 * s); // pillar
                g.DrawLine(scalePen, 4 * s, 6 * s, 16 * s, 6 * s);   // beam
                g.DrawLine(scalePen, 6 * s, 16 * s, 14 * s, 16 * s); // base

                // Pans
                using var panBrush = new SolidBrush(Color.FromArgb(245, 158, 11));
                g.DrawLine(scalePen, 4 * s, 6 * s, 2.5f * s, 11 * s);
                g.DrawLine(scalePen, 4 * s, 6 * s, 5.5f * s, 11 * s);
                g.FillPie(panBrush, 1.5f * s, 9.5f * s, 5 * s, 3.5f * s, 0, 180);

                g.DrawLine(scalePen, 16 * s, 6 * s, 14.5f * s, 11 * s);
                g.DrawLine(scalePen, 16 * s, 6 * s, 17.5f * s, 11 * s);
                g.FillPie(panBrush, 13.5f * s, 9.5f * s, 5 * s, 3.5f * s, 0, 180);
                break;
            }
            case "Monoisotopic Mass":
            {
                // Violet Microscope / Mass Spec Spectrometry
                using var brush = new SolidBrush(Color.FromArgb(124, 58, 237));
                using var pen = new Pen(Color.FromArgb(124, 58, 237), 1.8f * s);
                g.DrawLine(pen, 13 * s, 4 * s, 7 * s, 12 * s); // tube
                g.FillEllipse(brush, 11.5f * s, 2.5f * s, 4 * s, 3 * s); // eyepiece
                g.FillRectangle(brush, 5 * s, 12 * s, 7 * s, 2 * s);     // stage
                g.DrawLine(pen, 9 * s, 12 * s, 9 * s, 16 * s);           // arm
                g.FillRectangle(brush, 4 * s, 15.5f * s, 10 * s, 2 * s); // base
                break;
            }
            case "LogP / TPSA":
            {
                // Cyan / Teal Partition Droplet (Octanol/Water)
                using var path = new GraphicsPath();
                path.AddBezier(10 * s, 2 * s, 16 * s, 10 * s, 16 * s, 16 * s, 10 * s, 17.5f * s);
                path.AddBezier(10 * s, 17.5f * s, 4 * s, 16 * s, 4 * s, 10 * s, 10 * s, 2 * s);
                using var brushTeal = new SolidBrush(Color.FromArgb(14, 165, 233));
                g.FillPath(brushTeal, path);
                using var innerPen = new Pen(Color.White, 1.2f * s);
                g.DrawLine(innerPen, 10 * s, 4 * s, 10 * s, 16 * s);
                break;
            }
            case "Rings & Aromaticity":
            {
                // Royal Blue Bicyclic Aromatic Hexagon + Inner Ring
                using var ringPen = new Pen(Color.FromArgb(37, 99, 235), 1.6f * s);
                PointF[] hex =
                {
                    new(10 * s, 3 * s),
                    new(16 * s, 6.5f * s),
                    new(16 * s, 13.5f * s),
                    new(10 * s, 17 * s),
                    new(4 * s, 13.5f * s),
                    new(4 * s, 6.5f * s)
                };
                g.DrawPolygon(ringPen, hex);
                using var aromPen = new Pen(Color.FromArgb(59, 130, 246), 1.2f * s);
                g.DrawEllipse(aromPen, 6.8f * s, 6.8f * s, 6.4f * s, 6.4f * s);
                break;
            }
            case "3D Complexity (Fsp3)":
            {
                // Violet/Emerald Tetrahedral sp3 Stereocenter
                using var bondPen = new Pen(Color.FromArgb(109, 40, 217), 1.5f * s);
                g.DrawLine(bondPen, 10 * s, 10.5f * s, 10 * s, 3.5f * s);
                g.DrawLine(bondPen, 10 * s, 10.5f * s, 4 * s, 15.5f * s);
                g.DrawLine(bondPen, 10 * s, 10.5f * s, 16 * s, 15.5f * s);
                using var centerBrush = new SolidBrush(Color.FromArgb(16, 185, 129));
                using var nodeBrush = new SolidBrush(Color.FromArgb(139, 92, 246));
                g.FillEllipse(nodeBrush, 8 * s, 2 * s, 4 * s, 4 * s);
                g.FillEllipse(nodeBrush, 2.5f * s, 13.5f * s, 4 * s, 4 * s);
                g.FillEllipse(nodeBrush, 13.5f * s, 13.5f * s, 4 * s, 4 * s);
                g.FillEllipse(centerBrush, 7.5f * s, 8 * s, 5 * s, 5 * s);
                break;
            }
            case "Canonical SMILES":
            {
                // Slate Chemical Chain (Benzene Ring + Double Bond)
                using var bondPen = new Pen(Color.FromArgb(51, 65, 85), 1.6f * s);
                PointF[] pts =
                {
                    new(10 * s, 3.5f * s),
                    new(16 * s, 7 * s),
                    new(16 * s, 13 * s),
                    new(10 * s, 16.5f * s),
                    new(4 * s, 13 * s),
                    new(4 * s, 7 * s)
                };
                g.DrawPolygon(bondPen, pts);
                using var innerPen = new Pen(Color.FromArgb(100, 116, 139), 1.0f * s);
                g.DrawLine(innerPen, 6.5f * s, 8.5f * s, 6.5f * s, 11.5f * s);
                break;
            }
            case "InChI":
            {
                // Teal IUPAC Landmark Column / Badge
                using var badgeBrush = new SolidBrush(Color.FromArgb(13, 148, 136));
                g.FillPolygon(badgeBrush, new PointF[] { new(10 * s, 3 * s), new(16 * s, 6 * s), new(4 * s, 6 * s) });
                g.FillRectangle(badgeBrush, 5 * s, 7 * s, 2 * s, 7 * s);
                g.FillRectangle(badgeBrush, 9 * s, 7 * s, 2 * s, 7 * s);
                g.FillRectangle(badgeBrush, 13 * s, 7 * s, 2 * s, 7 * s);
                g.FillRectangle(badgeBrush, 4 * s, 14.5f * s, 12 * s, 2.5f * s);
                break;
            }
            case "InChIKey":
            {
                // Golden Hash Security Key
                using var keyPen = new Pen(Color.FromArgb(202, 138, 4), 1.8f * s);
                g.DrawEllipse(keyPen, 4 * s, 4 * s, 6 * s, 6 * s);
                g.DrawLine(keyPen, 9 * s, 9 * s, 16 * s, 16 * s); // stem
                g.DrawLine(keyPen, 13 * s, 13 * s, 15 * s, 11 * s); // tooth 1
                g.DrawLine(keyPen, 15 * s, 15 * s, 17 * s, 13 * s); // tooth 2
                break;
            }
            default:
            {
                // Generic property bullet
                using var brush = new SolidBrush(Color.FromArgb(100, 116, 139));
                g.FillEllipse(brush, 6 * s, 6 * s, 8 * s, 8 * s);
                break;
            }
        }

        return bmp;
    }

    private static PointF[] BuildHexPoints(float cx, float cy, float radius)
    {
        var pts = new PointF[6];
        for (int i = 0; i < 6; i++)
        {
            double angle = (-90.0 + i * 60.0) * Math.PI / 180.0;
            pts[i] = new PointF(
                cx + (float)(radius * Math.Cos(angle)),
                cy + (float)(radius * Math.Sin(angle)));
        }
        return pts;
    }

    private static void DrawTileCard(Graphics g, float s, Color fillColor, Color borderColor, float borderWidth = 1.0f)
    {
        float inset = 0.6f * s;
        float span = 16f * s - inset * 2f;
        using var cardPath = CreateRoundedRectPath(new RectangleF(inset, inset, span, span), 2.5f * s);
        using var fill = new SolidBrush(fillColor);
        using var border = new Pen(borderColor, Math.Max(1.0f, borderWidth * s));
        g.FillPath(fill, cardPath);
        g.DrawPath(border, cardPath);
    }

    private static void DrawAtomDot(Graphics g, PointF center, float radius, Color fillColor, Color? haloColor = null)
    {
        if (haloColor.HasValue)
        {
            using var halo = new SolidBrush(haloColor.Value);
            float hr = radius * 1.32f;
            g.FillEllipse(halo, center.X - hr, center.Y - hr, hr * 2f, hr * 2f);
        }
        using var brush = new SolidBrush(fillColor);
        g.FillEllipse(brush, center.X - radius, center.Y - radius, radius * 2f, radius * 2f);
    }

    /// <summary>
    /// Returns the designed ribbon icon for each of the 9 quick Style Presets (intended for the 3x3 icon-only
    /// Styles ribbon group). Uses the embedded SVG-derived PNG set (assets/icons/styles/png), falling back to the
    /// GDI+ vector drawing only if the embedded resource cannot be loaded.
    /// </summary>
    public static Bitmap CreateStylePresetRibbonBitmap(StylePresetId preset, int size = 24)
    {
        int px = Math.Max(16, size);
        string? baseName = preset switch
        {
            StylePresetId.Default => "preset-standard",
            StylePresetId.Acs => "preset-acs",
            StylePresetId.AcsColor => "preset-acs-color",
            StylePresetId.Patent => "preset-patent",
            StylePresetId.Textbook => "preset-textbook",
            StylePresetId.Expanded => "preset-expanded",
            StylePresetId.Slide => "preset-slide",
            StylePresetId.Dark => "preset-dark",
            StylePresetId.DarkMono => "preset-dark-mono",
            _ => null
        };
        return (baseName != null ? LoadEmbeddedStyleIcon(baseName, px, new[] { 16, 20, 24, 32 }) : null)
               ?? CreateStylePresetRibbonBitmapVectorFallback(preset, px);
    }

    /// <summary>
    /// Loads an embedded pre-rendered style icon PNG: exact size when available, otherwise the nearest larger
    /// variant (or the largest) resampled to exactly <paramref name="px"/>. Returns null when unavailable.
    /// </summary>
    private static Bitmap? LoadEmbeddedStyleIcon(string baseName, int px, int[] availableSizes)
    {
        try
        {
            int pick = availableSizes[availableSizes.Length - 1];
            foreach (var s in availableSizes)
            {
                if (s >= px) { pick = s; break; }
            }

            var asm = typeof(UiIcons).Assembly;
            using var stream = asm.GetManifestResourceStream($"Smiles2Img.StyleIcons.{baseName}-{pick}.png");
            if (stream == null) return null;
            using var src = new Bitmap(stream);

            var bmp = new Bitmap(px, px, System.Drawing.Imaging.PixelFormat.Format32bppPArgb);
            using var g = Graphics.FromImage(bmp);
            g.Clear(Color.Transparent);
            if (src.Width == px && src.Height == px)
            {
                g.DrawImageUnscaled(src, 0, 0);
            }
            else
            {
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.DrawImage(src, new Rectangle(0, 0, px, px));
            }
            return bmp;
        }
        catch
        {
            return null;
        }
    }

    private static Bitmap CreateStylePresetRibbonBitmapVectorFallback(StylePresetId preset, int size = 24)
    {
        int px = Math.Max(16, size);
        var bmp = new Bitmap(px, px, System.Drawing.Imaging.PixelFormat.Format32bppPArgb);
        using var g = Graphics.FromImage(bmp);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
        g.Clear(Color.Transparent);

        float s = px / 16f;

        switch (preset)
        {
            case StylePresetId.Default:
            {
                // Standard Color: white tile + medium slate hexagon + red O & blue N CPK dots
                DrawTileCard(g, s, Color.White, Color.FromArgb(203, 213, 225), 0.95f);
                var hex = BuildHexPoints(8f * s, 8.2f * s, 4.3f * s);
                using (var pen = new Pen(Color.FromArgb(30, 41, 59), Math.Max(1.15f, 1.35f * s)) { LineJoin = LineJoin.Round })
                    g.DrawPolygon(pen, hex);
                using (var innerPen = new Pen(Color.FromArgb(71, 85, 105), Math.Max(0.9f, 0.95f * s)))
                    g.DrawEllipse(innerPen, 5.8f * s, 6.0f * s, 4.4f * s, 4.4f * s);
                DrawAtomDot(g, hex[0], 1.75f * s, Color.FromArgb(220, 38, 38), Color.White);
                DrawAtomDot(g, hex[2], 1.75f * s, Color.FromArgb(37, 99, 235), Color.White);
                break;
            }
            case StylePresetId.Acs:
            {
                // ACS Journal (1996 B&W): paper card + crisp thin pure black hexagon + inner double-bond bars
                DrawTileCard(g, s, Color.White, Color.FromArgb(148, 163, 184), 0.95f);
                var hex = BuildHexPoints(8f * s, 8f * s, 4.6f * s);
                using (var pen = new Pen(Color.FromArgb(15, 23, 42), Math.Max(0.9f, 0.95f * s)) { LineJoin = LineJoin.Round })
                    g.DrawPolygon(pen, hex);
                using var dbl = new Pen(Color.FromArgb(15, 23, 42), Math.Max(0.8f, 0.8f * s));
                g.DrawLine(dbl, 5.2f * s, 6.5f * s, 5.2f * s, 9.5f * s);
                g.DrawLine(dbl, 8.0f * s, 4.9f * s, 10.6f * s, 6.4f * s);
                g.DrawLine(dbl, 10.6f * s, 9.6f * s, 8.0f * s, 11.1f * s);
                break;
            }
            case StylePresetId.AcsColor:
            {
                // ACS Journal (1996 Color): thin journal hexagon + CPK red/blue tips + subtle bottom journal accent bar
                DrawTileCard(g, s, Color.White, Color.FromArgb(148, 163, 184), 0.95f);
                using (var barBlue = new SolidBrush(Color.FromArgb(2, 132, 199)))
                    g.FillRectangle(barBlue, 1.5f * s, 13.0f * s, 6.5f * s, 1.6f * s);
                using (var barRed = new SolidBrush(Color.FromArgb(220, 38, 38)))
                    g.FillRectangle(barRed, 8.0f * s, 13.0f * s, 6.5f * s, 1.6f * s);

                var hex = BuildHexPoints(8f * s, 7.2f * s, 4.1f * s);
                using (var pen = new Pen(Color.FromArgb(15, 23, 42), Math.Max(0.9f, 0.95f * s)) { LineJoin = LineJoin.Round })
                    g.DrawPolygon(pen, hex);
                DrawAtomDot(g, hex[1], 1.55f * s, Color.FromArgb(220, 38, 38), Color.White);
                DrawAtomDot(g, hex[4], 1.55f * s, Color.FromArgb(37, 99, 235), Color.White);
                break;
            }
            case StylePresetId.Patent:
            {
                // Patent (Bold B&W): heavy charcoal border + extra-bold black hexagon + terminal methyl stub
                DrawTileCard(g, s, Color.White, Color.FromArgb(71, 85, 105), 1.15f);
                var hex = BuildHexPoints(7.0f * s, 8.5f * s, 3.8f * s);
                using (var pen = new Pen(Color.Black, Math.Max(1.8f, 2.0f * s)) { LineJoin = LineJoin.Round })
                {
                    g.DrawPolygon(pen, hex);
                    g.DrawLine(pen, hex[1], new PointF(12.9f * s, 4.9f * s));
                }
                DrawAtomDot(g, new PointF(12.9f * s, 4.9f * s), 1.35f * s, Color.Black);
                break;
            }
            case StylePresetId.Textbook:
            {
                // Textbook (All-C Color): soft sky card + bold vector 'C' (blue) bonded to CPK red & green heteroatoms
                DrawTileCard(g, s, Color.FromArgb(239, 246, 255), Color.FromArgb(96, 165, 250), 1.0f);
                using (var bondPen = new Pen(Color.FromArgb(51, 65, 85), Math.Max(1.1f, 1.25f * s)) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                {
                    g.DrawLine(bondPen, 8.8f * s, 6.8f * s, 12.2f * s, 4.8f * s);
                    g.DrawLine(bondPen, 8.8f * s, 9.4f * s, 12.2f * s, 11.4f * s);
                }
                using (var cPen = new Pen(Color.FromArgb(29, 78, 216), Math.Max(1.6f, 1.85f * s)) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                {
                    g.DrawArc(cPen, 3.2f * s, 4.4f * s, 6.2f * s, 7.2f * s, 48f, 264f);
                }
                DrawAtomDot(g, new PointF(12.2f * s, 4.8f * s), 1.65f * s, Color.FromArgb(220, 38, 38));
                DrawAtomDot(g, new PointF(12.2f * s, 11.4f * s), 1.65f * s, Color.FromArgb(22, 163, 74));
                break;
            }
            case StylePresetId.Expanded:
            {
                // Exam / Expanded (Full H B&W): exam white card + bold monochrome 'H' with explicit bond ticks
                DrawTileCard(g, s, Color.White, Color.FromArgb(51, 65, 85), 1.05f);
                using (var tickPen = new Pen(Color.FromArgb(71, 85, 105), Math.Max(1.0f, 1.1f * s)) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                {
                    g.DrawLine(tickPen, 2.5f * s, 8.0f * s, 4.5f * s, 8.0f * s);
                    g.DrawLine(tickPen, 11.5f * s, 8.0f * s, 13.5f * s, 8.0f * s);
                }
                using (var hPen = new Pen(Color.FromArgb(15, 23, 42), Math.Max(1.5f, 1.7f * s)) { StartCap = LineCap.Round, EndCap = LineCap.Round })
                {
                    g.DrawLine(hPen, 5.5f * s, 4.2f * s, 5.5f * s, 11.8f * s);
                    g.DrawLine(hPen, 10.5f * s, 4.2f * s, 10.5f * s, 11.8f * s);
                    g.DrawLine(hPen, 5.5f * s, 8.0f * s, 10.5f * s, 8.0f * s);
                }
                break;
            }
            case StylePresetId.Slide:
            {
                // Presentation (Bold Color): bright slide card + amber top accent bar + bold vibrant CPK hexagon
                DrawTileCard(g, s, Color.White, Color.FromArgb(245, 158, 11), 1.05f);
                using (var topBar = new SolidBrush(Color.FromArgb(245, 158, 11)))
                    g.FillRectangle(topBar, 1.5f * s, 1.4f * s, 13.0f * s, 2.0f * s);
                var hex = BuildHexPoints(8f * s, 9.0f * s, 3.8f * s);
                using (var pen = new Pen(Color.FromArgb(30, 58, 138), Math.Max(1.6f, 1.8f * s)) { LineJoin = LineJoin.Round })
                    g.DrawPolygon(pen, hex);
                DrawAtomDot(g, hex[0], 1.7f * s, Color.FromArgb(239, 68, 68), Color.White);
                DrawAtomDot(g, hex[2], 1.7f * s, Color.FromArgb(16, 185, 129), Color.White);
                DrawAtomDot(g, hex[4], 1.7f * s, Color.FromArgb(37, 99, 235), Color.White);
                break;
            }
            case StylePresetId.Dark:
            {
                // Dark Slide (Pastel Color): deep navy card + crisp white hexagon + luminous pastel CPK dots
                DrawTileCard(g, s, Color.FromArgb(15, 23, 42), Color.FromArgb(71, 85, 105), 1.0f);
                var hex = BuildHexPoints(8f * s, 8.1f * s, 4.3f * s);
                using (var pen = new Pen(Color.FromArgb(248, 250, 252), Math.Max(1.25f, 1.45f * s)) { LineJoin = LineJoin.Round })
                    g.DrawPolygon(pen, hex);
                DrawAtomDot(g, hex[0], 1.85f * s, Color.FromArgb(251, 113, 133)); // pastel coral O
                DrawAtomDot(g, hex[2], 1.85f * s, Color.FromArgb(56, 189, 248));  // pastel sky N
                DrawAtomDot(g, hex[4], 1.85f * s, Color.FromArgb(52, 211, 153));  // pastel mint Cl/F
                break;
            }
            case StylePresetId.DarkMono:
            default:
            {
                // Dark Slide (Pure White): deep charcoal card + crisp pure white monochrome hexagon + inner ring
                DrawTileCard(g, s, Color.FromArgb(17, 24, 39), Color.FromArgb(100, 116, 139), 1.0f);
                var hex = BuildHexPoints(8f * s, 8f * s, 4.4f * s);
                using (var pen = new Pen(Color.White, Math.Max(1.35f, 1.55f * s)) { LineJoin = LineJoin.Round })
                    g.DrawPolygon(pen, hex);
                using (var innerPen = new Pen(Color.FromArgb(226, 232, 240), Math.Max(0.9f, 1.0f * s)))
                    g.DrawEllipse(innerPen, 5.9f * s, 5.9f * s, 4.2f * s, 4.2f * s);
                break;
            }
        }

        return bmp;
    }

    public enum StructureRibbonIconKind
    {
        InCell,
        Float2D,
        ChemicalMenu,
        StyleCustomize
    }

    /// <summary>
    /// Renders crisp, DPI-aware 32bpp premultiplied ARGB vector icons for the unified
    /// Insert / Edit In-cell, Insert / Edit Float (and Word/PowerPoint Insert / Edit Structure),
    /// and top-level Chemical Structure context-menu items across Excel, Word, and PowerPoint.
    /// Tuned separately for large (32 DIP) ribbon buttons and compact (16 DIP) context menus.
    /// </summary>
    public static Bitmap CreateStructureRibbonBitmap(StructureRibbonIconKind kind, int size = 32)
    {
        if (kind == StructureRibbonIconKind.StyleCustomize)
        {
            var styleIcon = LoadEmbeddedStyleIcon("customize-style", Math.Max(16, size), new[] { 16, 20, 24, 32, 40, 48, 64 });
            if (styleIcon != null) return styleIcon;
            kind = StructureRibbonIconKind.ChemicalMenu;
        }
        int px = Math.Max(16, size);
        var bmp = new Bitmap(px, px, System.Drawing.Imaging.PixelFormat.Format32bppPArgb);
        using var g = Graphics.FromImage(bmp);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
        g.Clear(Color.Transparent);

        float s = px / 32f; // normalize to 32x32 logical canvas
        bool compact = px <= 24;

        Color ink = Color.FromArgb(46, 54, 66);
        Color gridLine = Color.FromArgb(110, 120, 134);
        Color fluentBlue = Color.FromArgb(0, 120, 212);
        Color sheetFill = Color.FromArgb(243, 246, 250);
        Color activeCellFill = Color.FromArgb(219, 237, 254);

        switch (kind)
        {
            case StructureRibbonIconKind.InCell:
            {
                // Spreadsheet 3x3 cell grid framing a highlighted active cell containing an aromatic benzene ring
                float gx = compact ? 2.0f * s : 2.5f * s;
                float gy = compact ? 3.5f * s : 4.0f * s;
                float gw = 32f * s - gx * 2f;
                float gh = 32f * s - gy * 2f;

                float colL = gx + gw * 0.16f;
                float colR = gx + gw * 0.84f;
                float rowT = gy + gh * 0.17f;
                float rowB = gy + gh * 0.83f;

                using (var bgBrush = new SolidBrush(sheetFill))
                    g.FillRectangle(bgBrush, gx, gy, gw, gh);
                using (var cellBrush = new SolidBrush(activeCellFill))
                    g.FillRectangle(cellBrush, colL, rowT, colR - colL, rowB - rowT);

                using (var gridPen = new Pen(gridLine, Math.Max(1.0f, (compact ? 1.45f : 1.15f) * s)))
                {
                    g.DrawRectangle(gridPen, gx, gy, gw, gh);
                    g.DrawLine(gridPen, colL, gy, colL, gy + gh);
                    g.DrawLine(gridPen, colR, gy, colR, gy + gh);
                    g.DrawLine(gridPen, gx, rowT, gx + gw, rowT);
                    g.DrawLine(gridPen, gx, rowB, gx + gw, rowB);
                }

                using (var activePen = new Pen(ink, Math.Max(1.1f, (compact ? 1.7f : 1.4f) * s)))
                    g.DrawRectangle(activePen, colL, rowT, colR - colL, rowB - rowT);

                float cx = 16.0f * s;
                float cy = 16.0f * s;
                float r = (compact ? 6.2f : 6.1f) * s;
                var hex = BuildHexPoints(cx, cy, r);
                using (var hexPen = new Pen(fluentBlue, Math.Max(1.25f, (compact ? 2.1f : 1.55f) * s)) { LineJoin = LineJoin.Round })
                    g.DrawPolygon(hexPen, hex);
                if (!compact || px >= 20)
                {
                    float ir = r * 0.52f;
                    using var aromPen = new Pen(fluentBlue, Math.Max(0.95f, (compact ? 1.35f : 1.1f) * s));
                    g.DrawEllipse(aromPen, cx - ir, cy - ir, ir * 2f, ir * 2f);
                }
                break;
            }
            case StructureRibbonIconKind.Float2D:
            {
                // Elevated floating 2D canvas card with 4 blue corner resize handles over an offset sheet layer
                float cardW = (compact ? 20.0f : 20.5f) * s;
                float cardH = (compact ? 19.0f : 19.5f) * s;
                float backX = (compact ? 8.8f : 8.5f) * s;
                float backY = (compact ? 9.2f : 9.0f) * s;
                float frontX = (compact ? 3.8f : 3.8f) * s;
                float frontY = (compact ? 4.0f : 4.0f) * s;

                // Subtle drop-offset elevation shadow + background sheet layer
                using (var shadowBr = new SolidBrush(Color.FromArgb(115, 100, 116, 139)))
                    g.FillRectangle(shadowBr, backX + 1.0f * s, backY + 1.0f * s, cardW, cardH);
                using (var backBr = new SolidBrush(Color.FromArgb(228, 234, 242)))
                    g.FillRectangle(backBr, backX, backY, cardW, cardH);
                using (var backPen = new Pen(gridLine, Math.Max(1.0f, (compact ? 1.35f : 1.1f) * s)))
                    g.DrawRectangle(backPen, backX, backY, cardW, cardH);

                // Foreground floating 2D canvas card
                using (var cardBr = new SolidBrush(Color.FromArgb(252, 253, 255)))
                    g.FillRectangle(cardBr, frontX, frontY, cardW, cardH);
                using (var cardPen = new Pen(ink, Math.Max(1.1f, (compact ? 1.6f : 1.3f) * s)))
                    g.DrawRectangle(cardPen, frontX, frontY, cardW, cardH);

                // 4 Fluent Blue selection/resize corner handles
                float hs = Math.Max(2.2f, (compact ? 4.0f : 3.4f) * s);
                float hh = hs / 2f;
                using (var handleBr = new SolidBrush(fluentBlue))
                {
                    g.FillRectangle(handleBr, frontX - hh, frontY - hh, hs, hs);
                    g.FillRectangle(handleBr, frontX + cardW - hh, frontY - hh, hs, hs);
                    g.FillRectangle(handleBr, frontX - hh, frontY + cardH - hh, hs, hs);
                    g.FillRectangle(handleBr, frontX + cardW - hh, frontY + cardH - hh, hs, hs);
                }

                // Benzene ring (+ side substituent bond on large/high-DPI) inside the floating card
                float cx = frontX + cardW * (compact ? 0.50f : 0.45f);
                float cy = frontY + cardH * 0.52f;
                float r = (compact ? 5.8f : 5.6f) * s;
                var hex = BuildHexPoints(cx, cy, r);
                using (var hexPen = new Pen(fluentBlue, Math.Max(1.25f, (compact ? 2.1f : 1.5f) * s))
                {
                    LineJoin = LineJoin.Round,
                    StartCap = LineCap.Round,
                    EndCap = LineCap.Round
                })
                {
                    g.DrawPolygon(hexPen, hex);
                    if (!compact || px >= 22)
                    {
                        g.DrawLine(hexPen, hex[1], new PointF(hex[1].X + 3.4f * s, hex[1].Y - 1.9f * s));
                    }
                }
                if (!compact || px >= 20)
                {
                    float ir = r * 0.51f;
                    using var aromPen = new Pen(fluentBlue, Math.Max(0.95f, (compact ? 1.35f : 1.05f) * s));
                    g.DrawEllipse(aromPen, cx - ir, cy - ir, ir * 2f, ir * 2f);
                }
                break;
            }
            case StructureRibbonIconKind.ChemicalMenu:
            default:
            {
                // Standalone crisp chemical structure emblem for top-level "Chemical Structure" right-click menus:
                // ice-blue filled aromatic benzene ring + fluent blue bonds + substituent bond with CPK red O atom
                float cx = 13.8f * s;
                float cy = 16.8f * s;
                float r = 9.4f * s;
                var hex = BuildHexPoints(cx, cy, r);
                var tip = new PointF(hex[1].X + 5.2f * s, hex[1].Y - 3.2f * s);

                using (var fillBr = new SolidBrush(Color.FromArgb(224, 242, 254)))
                    g.FillPolygon(fillBr, hex);

                using (var bondPen = new Pen(fluentBlue, Math.Max(1.5f, 2.35f * s))
                {
                    LineJoin = LineJoin.Round,
                    StartCap = LineCap.Round,
                    EndCap = LineCap.Round
                })
                {
                    g.DrawPolygon(bondPen, hex);
                    g.DrawLine(bondPen, hex[1], tip);
                }

                float ir = r * 0.52f;
                using (var aromPen = new Pen(fluentBlue, Math.Max(1.1f, 1.65f * s)))
                    g.DrawEllipse(aromPen, cx - ir, cy - ir, ir * 2f, ir * 2f);

                // CPK oxygen-red terminal heteroatom dot with crisp white halo for contrast on both light and dark menus
                DrawAtomDot(g, tip, Math.Max(2.0f, 3.1f * s), Color.FromArgb(220, 38, 38), Color.FromArgb(235, 255, 255, 255));
                break;
            }
        }

        return bmp;
    }
}
