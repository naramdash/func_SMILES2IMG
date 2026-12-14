using System;
using System.Drawing;
using System.Threading;
using System.Windows.Forms;

namespace Smiles2Img.UI;

public enum ToastKind
{
    Copied = 0,
    Info = 1,
    Warning = 2
}

/// <summary>
/// Lightweight, non-blocking floating toast positioned near the cursor using standard Windows colors,
/// clamped to the active monitor working area without stealing focus.
/// Uses a single resident background STA UI thread and reusable hidden form so rapid consecutive
/// notifications update in place instead of spawning a new OS thread per notification.
/// </summary>
public sealed class FloatingToast : Form
{
    public const string BrandPrefix = "func_SMILES2IMG";
    private const int WS_EX_NOACTIVATE = 0x08000000;
    private const int WS_EX_TOOLWINDOW = 0x00000080;
    private const int WS_EX_TOPMOST = 0x00000008;

    private static readonly object HostSync = new();
    private static FloatingToast? _residentToast;
    private static Thread? _residentThread;
    private static int _hostGeneration;

    internal static bool IsResidentRunning
    {
        get
        {
            lock (HostSync)
            {
                return _residentToast != null &&
                       !_residentToast.IsDisposed &&
                       _residentToast.IsHandleCreated &&
                       _residentThread != null &&
                       _residentThread.IsAlive;
            }
        }
    }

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

    private FloatingToast()
    {
        float dpiScale = DialogHelper.GetDpiScale(this);

        FormBorderStyle = FormBorderStyle.None;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.Manual;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        Font = UiTheme.BaseUiFont;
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
            MaximumSize = new Size((int)(440 * dpiScale), 0),
            Dock = DockStyle.Fill
        };

        _innerPanel.Controls.Add(_label);
        Controls.Add(_innerPanel);

        _hideTimer = new System.Windows.Forms.Timer { Interval = 1500 };
        _hideTimer.Tick += (_, _) =>
        {
            _hideTimer.Stop();
            Hide();
        };
    }

    internal static string FormatToastText(string title, string value, ToastKind kind)
    {
        var cleanTitle = (title ?? "").Trim();
        if (kind == ToastKind.Copied)
        {
            var header = string.IsNullOrEmpty(cleanTitle) ? "Copied" : $"Copied {cleanTitle}";
            return $"{BrandPrefix} | {header}: {Truncate(value, 60)}";
        }

        var truncated = Truncate(value, 140);
        if (string.IsNullOrEmpty(cleanTitle))
            return $"{BrandPrefix} | {truncated}";
        if (string.IsNullOrEmpty(truncated))
            return $"{BrandPrefix} | {cleanTitle}";
        return $"{BrandPrefix} | {cleanTitle} — {truncated}";
    }

    private void Present(string title, string value, ToastKind kind, int? durationMs)
    {
        float dpiScale = DialogHelper.GetDpiScale(this);
        Color bgColor = kind switch
        {
            ToastKind.Warning => Color.FromArgb(255, 244, 229),
            ToastKind.Info => Color.FromArgb(239, 246, 255),
            _ => SystemColors.Info
        };
        Color fgColor = kind == ToastKind.Info ? Color.FromArgb(15, 23, 42) : SystemColors.InfoText;

        _innerPanel.BackColor = bgColor;
        _label.BackColor = bgColor;
        _label.ForeColor = fgColor;
        _label.MaximumSize = new Size((int)(440 * dpiScale), 0);
        _label.Text = FormatToastText(title, value, kind);

        PerformLayout();
        var preferred = GetPreferredSize(Size.Empty);
        var mouse = Cursor.Position;
        var area = Screen.FromPoint(mouse).WorkingArea;
        int margin = (int)(8 * dpiScale);
        int x = Math.Max(area.Left + margin, Math.Min(mouse.X + (int)(16 * dpiScale), area.Right - preferred.Width - margin));
        int y = Math.Max(area.Top + margin, Math.Min(mouse.Y + (int)(20 * dpiScale), area.Bottom - preferred.Height - margin));
        Location = new Point(x, y);

        int defaultMs = kind switch
        {
            ToastKind.Warning => 2400,
            ToastKind.Info => 2200,
            _ => 1500
        };
        _hideTimer.Stop();
        _hideTimer.Interval = durationMs.HasValue ? Math.Max(800, durationMs.Value) : defaultMs;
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

    private static FloatingToast? EnsureResidentToast()
    {
        FloatingToast? existing;
        lock (HostSync)
        {
            existing = _residentToast;
            if (existing != null && !existing.IsDisposed && existing.IsHandleCreated)
                return existing;
        }

        var readyTcs = new System.Threading.Tasks.TaskCompletionSource<bool>(System.Threading.Tasks.TaskCreationOptions.RunContinuationsAsynchronously);
        int targetGeneration;
        lock (HostSync)
        {
            existing = _residentToast;
            if (existing != null && !existing.IsDisposed && existing.IsHandleCreated)
                return existing;

            targetGeneration = ++_hostGeneration;

            var thread = new Thread(() =>
            {
                FloatingToast? localToast = null;
                try
                {
                    localToast = new FloatingToast();
                    // Force handle creation before starting hidden message loop so BeginInvoke works immediately.
                    _ = localToast.Handle;

                    bool aborted;
                    lock (HostSync)
                    {
                        aborted = _hostGeneration != targetGeneration;
                        if (!aborted)
                            _residentToast = localToast;
                    }

                    readyTcs.TrySetResult(true);
                    if (aborted)
                        return;

                    Application.Run();
                }
                catch
                {
                    readyTcs.TrySetResult(false);
                }
                finally
                {
                    lock (HostSync)
                    {
                        if (ReferenceEquals(_residentToast, localToast))
                            _residentToast = null;
                        if (ReferenceEquals(_residentThread, Thread.CurrentThread))
                            _residentThread = null;
                    }

                    try
                    {
                        if (localToast != null && !localToast.IsDisposed)
                            localToast.Dispose();
                    }
                    catch { }
                }
            });
            thread.Name = "Smiles2Img.ToastLoop";
            thread.SetApartmentState(ApartmentState.STA);
            thread.IsBackground = true;
            _residentThread = thread;
            thread.Start();
        }

        readyTcs.Task.Wait(1500);
        lock (HostSync)
            return _hostGeneration == targetGeneration ? _residentToast : null;
    }

    /// <summary>
    /// Deterministically shuts down the resident toast STA UI thread and hidden HWND
    /// during Office add-in teardown so Win32 window destruction never races CLR exit.
    /// Idempotent and safe to restart on a subsequent <see cref="Show(string, string, ToastKind, int?)"/> call.
    /// </summary>
    public static void Shutdown()
    {
        FloatingToast? toast;
        Thread? thread;
        lock (HostSync)
        {
            _hostGeneration++;
            toast = _residentToast;
            thread = _residentThread;
            _residentToast = null;
            _residentThread = null;
        }

        if (toast != null)
        {
            try
            {
                if (!toast.IsDisposed && toast.IsHandleCreated)
                {
                    toast.BeginInvoke((Action)(() =>
                    {
                        try { toast._hideTimer.Stop(); } catch { }
                        try { toast.Close(); } catch { }
                        try { toast.Dispose(); } catch { }
                        try { Application.ExitThread(); } catch { }
                    }));
                }
            }
            catch { }
        }

        if (thread != null && thread.IsAlive && thread != Thread.CurrentThread)
        {
            try { thread.Join(500); } catch { }
        }
    }

    public static void Show(string title, string value, bool isWarning = false)
        => Show(title, value, isWarning ? ToastKind.Warning : ToastKind.Copied, durationMs: null);

    public static void Show(string title, string value, ToastKind kind, int? durationMs = null)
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
                        toast.Present(title, value, kind, durationMs);
                }
                catch { }
            }));
        }
        catch { }
    }
}
