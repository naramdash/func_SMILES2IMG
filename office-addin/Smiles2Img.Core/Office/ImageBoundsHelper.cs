using System;
using System.Drawing;
using System.IO;

namespace Smiles2Img.Office;

/// <summary>
/// Reads PNG/bitmap pixel dimensions (via fast 24-byte IHDR header scan) and computes
/// aspect-ratio-preserving bounds for Office shape insertion and in-place replacement.
/// </summary>
public static class ImageBoundsHelper
{
    /// <summary>
    /// Reads PNG width and height directly from the 24-byte IHDR header without GDI+ pixel decoding.
    /// Falls back to GDI+ Image.FromStream only for non-PNG image buffers.
    /// </summary>
    public static bool TryReadImageDimensions(byte[]? imageBytes, out int width, out int height)
    {
        width = 0;
        height = 0;
        if (imageBytes == null || imageBytes.Length == 0) return false;

        // Fast path: PNG signature (89 50 4E 47 0D 0A 1A 0A) + IHDR width/height at bytes 16..23
        if (imageBytes.Length >= 24 &&
            imageBytes[0] == 0x89 && imageBytes[1] == 0x50 && imageBytes[2] == 0x4E && imageBytes[3] == 0x47 &&
            imageBytes[4] == 0x0D && imageBytes[5] == 0x0A && imageBytes[6] == 0x1A && imageBytes[7] == 0x0A)
        {
            uint w = ((uint)imageBytes[16] << 24) | ((uint)imageBytes[17] << 16) | ((uint)imageBytes[18] << 8) | imageBytes[19];
            uint h = ((uint)imageBytes[20] << 24) | ((uint)imageBytes[21] << 16) | ((uint)imageBytes[22] << 8) | imageBytes[23];
            if (w > 0 && h > 0 && w <= int.MaxValue && h <= int.MaxValue)
            {
                width = (int)w;
                height = (int)h;
                return true;
            }
            return false;
        }

        try
        {
            using var ms = new MemoryStream(imageBytes);
            using var img = Image.FromStream(ms, useEmbeddedColorManagement: false, validateImageData: false);
            if (img.Width > 0 && img.Height > 0)
            {
                width = img.Width;
                height = img.Height;
                return true;
            }
        }
        catch { }

        return false;
    }

    public static (float Left, float Top, float Width, float Height) FitReplacementBounds(
        float oldLeft, float oldTop, float oldWidth, float oldHeight, byte[] pngBytes)
    {
        float left = oldLeft;
        float top = oldTop;
        float newWidth = Math.Max(0f, oldWidth);
        float newHeight = Math.Max(0f, oldHeight);

        if (newWidth <= 0f || newHeight <= 0f)
            return (left, top, newWidth, newHeight);

        if (TryReadImageDimensions(pngBytes, out int imgW, out int imgH))
        {
            float aspect = imgW / (float)imgH;
            if (oldWidth / oldHeight > aspect)
            {
                newHeight = oldHeight;
                newWidth = oldHeight * aspect;
                left += (oldWidth - newWidth) / 2f;
            }
            else
            {
                newWidth = oldWidth;
                newHeight = oldWidth / aspect;
                top += (oldHeight - newHeight) / 2f;
            }
        }

        return (left, top, newWidth, newHeight);
    }

    /// <summary>
    /// Computes centered, aspect-ratio-preserving bounds inside a slide when converting a PowerPoint
    /// TextBox in-place, expanding thin single-line TextBoxes into a readable target box clamped to the slide.
    /// </summary>
    public static (float Left, float Top, float Width, float Height) FitTextBoxReplacementBounds(
        float boxLeft, float boxTop, float boxWidth, float boxHeight, float slideWidth, float slideHeight, byte[] pngBytes)
    {
        if (boxWidth >= 90f && boxHeight >= 75f)
            return FitReplacementBounds(boxLeft, boxTop, boxWidth, boxHeight, pngBytes);

        float cx = boxLeft + boxWidth / 2f;
        float cy = boxTop + boxHeight / 2f;
        float targetWidth = Math.Min(Math.Max(boxWidth, 160f), Math.Min(240f, Math.Max(120f, slideWidth - 24f)));
        float targetHeight = Math.Min(Math.Max(boxHeight, 88f), Math.Min(130f, Math.Max(80f, slideHeight - 24f)));

        var (left, top, width, height) = FitReplacementBounds(
            cx - targetWidth / 2f,
            cy - targetHeight / 2f,
            targetWidth,
            targetHeight,
            pngBytes);

        left = Math.Max(12f, Math.Min(left, Math.Max(12f, slideWidth - width - 12f)));
        top = Math.Max(12f, Math.Min(top, Math.Max(12f, slideHeight - height - 12f)));
        return (left, top, width, height);
    }

    public static (float Width, float Height) GetScaledDimensions(
        byte[] pngBytes, float defaultWidth = 300f, float defaultHeight = 200f, float scale = 1.0f, float minWidth = 0f, float maxWidth = float.MaxValue)
    {
        if (!TryReadImageDimensions(pngBytes, out int imgW, out int imgH))
            return (defaultWidth, defaultHeight);

        float aspect = imgW / (float)imgH;
        float width = imgW * scale;
        if (minWidth > 0f || maxWidth < float.MaxValue)
            width = Math.Max(minWidth, Math.Min(maxWidth, width));
        float height = width / aspect;
        return (width, height);
    }
}
