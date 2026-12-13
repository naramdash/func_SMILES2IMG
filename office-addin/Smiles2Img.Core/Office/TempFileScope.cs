using System;
using System.IO;

namespace Smiles2Img.Office;

/// <summary>
/// Writes binary payloads (PNG images, GLB 3D models) to unique temporary files for Office COM
/// AddPicture / Add3DModel calls and guarantees best-effort deletion afterward.
/// </summary>
public static class TempFileScope
{
    public static T WithTempFile<T>(byte[] bytes, string filePrefix, string extension, Func<string, T> action)
    {
        var ext = extension.StartsWith(".", StringComparison.Ordinal) ? extension : "." + extension;
        var tempFile = Path.Combine(Path.GetTempPath(), $"{filePrefix}_{Guid.NewGuid():N}{ext}");
        try
        {
            File.WriteAllBytes(tempFile, bytes);
            return action(tempFile);
        }
        finally
        {
            try { if (File.Exists(tempFile)) File.Delete(tempFile); } catch { }
        }
    }

    public static void WithTempFile(byte[] bytes, string filePrefix, string extension, Action<string> action)
    {
        WithTempFile<object?>(bytes, filePrefix, extension, path =>
        {
            action(path);
            return null;
        });
    }
}
