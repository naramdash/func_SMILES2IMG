using System;
using System.Drawing;
using System.Windows.Forms;

namespace Smiles2Img.UI;

/// <summary>
/// Centralizes shared WinForms UI fonts and semantic status colors on .NET Framework 4.8.
/// On net48, every read of SystemFonts.MessageBoxFont allocates a new unmanaged GDI+ Font handle;
/// caching one shared base font and disposing it in OfficeRuntimeShutdown eliminates per-dialog leaks.
/// </summary>
internal static class UiTheme
{
    private static readonly object FontSync = new();
    private static Font? _baseFont;
    private static Font? _boldFont;

    public static readonly Color SuccessText = Color.FromArgb(22, 101, 52);
    public static readonly Color WarningText = Color.FromArgb(180, 83, 9);
    public static readonly Color ErrorText = Color.FromArgb(185, 28, 28);

    public static Font BaseUiFont
    {
        get
        {
            lock (FontSync)
            {
                if (_baseFont == null)
                    _baseFont = SystemFonts.MessageBoxFont ?? new Font("Segoe UI", 9.0f);
                return _baseFont;
            }
        }
    }

    public static Font BoldUiFont
    {
        get
        {
            lock (FontSync)
            {
                if (_boldFont == null)
                    _boldFont = new Font(BaseUiFont, FontStyle.Bold);
                return _boldFont;
            }
        }
    }

    public static void DisposeCachedFonts()
    {
        lock (FontSync)
        {
            try { _boldFont?.Dispose(); } catch { }
            try { _baseFont?.Dispose(); } catch { }
            _boldFont = null;
            _baseFont = null;
        }
    }
}
