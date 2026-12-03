using System;
using System.Drawing;
using System.Threading;
using System.Windows.Forms;

namespace Smiles2Img.Editor;

/// <summary>
/// Lightweight, non-blocking floating toast positioned near the cursor using standard Windows colors,
/// clamped to the active monitor working area without stealing focus.
/// Uses a single resident background STA UI thread and reusable hidden form so rapid consecutive
/// copies update in place instead of spawning a new OS thread per notification.
/// </summary>
public sealed class CopiedToast : Form
{
    private const int WS_EX_NOACTIVATE = 0x08000000;
    private const int WS_EX_TOOLWINDOW = 0x00000080;
    private const int WS_EX_TOPMOST = 0x00000008;

    private static readonly object HostSync = new();
    private static CopiedToast? _residentToast;

    private readonly Panel _innerPanel;
    private readonly Label _label;
    private readonly System.Windows.Forms.Timer _hideTimer;

    protected override CreateParams CreateParams
    {
        get
        {
            var cp = base.CreateParams;
            cp.ExStyle |= WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW | WS_EX_TOPMOST;
            return cp;
        }
    }

    protected override bool ShowWithoutActivation => true;

    private CopiedToast()
    {
        float dpiScale = DialogHelper.GetDpiScale(this);

        FormBorderStyle = FormBorderStyle.None;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.Manual;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        Font = SystemFonts.MessageBoxFont ?? Control.DefaultFont;
        BackColor = SystemColors.ControlDark;
        Padding = new Padding(1);

        _innerPanel = new Panel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            BackColor = SystemColors.Info,
            Padding = new Padding((int)(12 * dpiScale), (int)(8 * dpiScale), (int)(12 * dpiScale), (int)(8 * dpiScale)),
            Dock = DockStyle.Fill
        };

        _label = new Label
        {
            Text = "",
            UseMnemonic = false,
            ForeColor = SystemColors.InfoText,
            BackColor = SystemColors.Info,
            AutoSize = true,
            MaximumSize = new Size((int)(360 * dpiScale), 0),
            Dock = DockStyle.Fill
        };

        _innerPanel.Controls.Add(_label);
        Controls.Add(_innerPanel);

        _hideTimer = new System.Windows.Forms.Timer { Interval = 1400 };
        _hideTimer.Tick += (_, _) =>
        {
            _hideTimer.Stop();
            Hide();
        };
    }

    private void Present(string title, string value, bool isWarning)
    {
        float dpiScale = DialogHelper.GetDpiScale(this);
        Color bgColor = isWarning ? Color.FromArgb(255, 244, 229) : SystemColors.Info;

        _innerPanel.BackColor = bgColor;
        _label.BackColor = bgColor;
        _label.ForeColor = SystemColors.InfoText;
        _label.MaximumSize = new Size((int)(360 * dpiScale), 0);

        string header = isWarning ? title : $"Copied {title}";
        _label.Text = $"{header}: {Truncate(value, 60)}";

        PerformLayout();
        var preferred = GetPreferredSize(Size.Empty);
        var mouse = Cursor.Position;
        var area = Screen.FromPoint(mouse).WorkingArea;
        int margin = (int)(8 * dpiScale);
        int x = Math.Max(area.Left + margin, Math.Min(mouse.X + (int)(16 * dpiScale), area.Right - preferred.Width - margin));
        int y = Math.Max(area.Top + margin, Math.Min(mouse.Y + (int)(20 * dpiScale), area.Bottom - preferred.Height - margin));
        Location = new Point(x, y);

        _hideTimer.Stop();
        _hideTimer.Interval = isWarning ? 2000 : 1400;
        if (!Visible)
            Show();
        else
            Refresh();
        _hideTimer.Start();
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _hideTimer?.Dispose();
        }
        base.Dispose(disposing);
    }

    private static string Truncate(string text, int maxLen)
    {
        if (string.IsNullOrWhiteSpace(text)) return "";
        text = text.Replace("\r", "").Replace("\n", " ").Trim();
        return text.Length <= maxLen ? text : text.Substring(0, maxLen - 3) + "...";
    }

    private static CopiedToast? EnsureResidentToast()
    {
        if (_residentToast != null && !_residentToast.IsDisposed && _residentToast.IsHandleCreated)
            return _residentToast;

        ManualResetEventSlim readyEvent;
        lock (HostSync)
        {
            if (_residentToast != null && !_residentToast.IsDisposed && _residentToast.IsHandleCreated)
                return _residentToast;

            readyEvent = new ManualResetEventSlim(false);

            var thread = new Thread(() =>
            {
                try
                {
                    var toast = new CopiedToast();
                    // Force handle creation before starting hidden message loop so BeginInvoke works immediately.
                    _ = toast.Handle;
                    _residentToast = toast;
                    readyEvent.Set();
                    Application.Run();
                }
                catch
                {
                    readyEvent.Set();
                }
            });
            thread.Name = "Smiles2Img.ToastLoop";
            thread.SetApartmentState(ApartmentState.STA);
            thread.IsBackground = true;
            thread.Start();
        }

        readyEvent.Wait(1500);
        return _residentToast;
    }

    public static void Show(string title, string value, bool isWarning = false)
    {
        try
        {
            var toast = EnsureResidentToast();
            if (toast == null || toast.IsDisposed || !toast.IsHandleCreated)
                return;

            toast.BeginInvoke((Action)(() =>
            {
                try
                {
                    if (!toast.IsDisposed)
                        toast.Present(title, value, isWarning);
                }
                catch { }
            }));
        }
        catch { }
    }
}
