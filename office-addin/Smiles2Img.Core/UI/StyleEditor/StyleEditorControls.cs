using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using Smiles2Img.Rendering;

namespace Smiles2Img.UI;

/// <summary>
/// TextBox with DPI-safe muted placeholder text rendered on WM_PAINT / WM_PRINTCLIENT when empty and unfocused.
/// Works identically in Office hosts (with visual styles) and standalone/test hosts without comctl32 v6 dependencies.
/// </summary>
internal sealed class HintTextBox : TextBox
{
    private const int WM_PAINT = 0x000F;
    private const int WM_PRINTCLIENT = 0x0318;
    private string _placeholder = "";

    public string Placeholder
    {
        get => _placeholder;
        set { _placeholder = value ?? ""; Invalidate(); }
    }

    protected override void OnGotFocus(EventArgs e)
    {
        base.OnGotFocus(e);
        if (TextLength == 0) Invalidate();
    }

    protected override void OnLostFocus(EventArgs e)
    {
        base.OnLostFocus(e);
        if (TextLength == 0) Invalidate();
    }

    private void DrawPlaceholder(Graphics g)
    {
        var rect = new Rectangle(3, 0, Math.Max(0, ClientSize.Width - 6), ClientSize.Height);
        TextRenderer.DrawText(
            g,
            _placeholder,
            Font,
            rect,
            Color.FromArgb(148, 163, 184),
            TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
    }

    protected override void WndProc(ref Message m)
    {
        base.WndProc(ref m);
        if (m.Msg != WM_PAINT && m.Msg != WM_PRINTCLIENT)
            return;
        if (TextLength != 0 || Focused || string.IsNullOrEmpty(_placeholder) || !Enabled)
            return;

        if (m.Msg == WM_PAINT)
        {
            using var g = Graphics.FromHwnd(Handle);
            DrawPlaceholder(g);
        }
        else if (m.WParam != IntPtr.Zero)
        {
            using var g = Graphics.FromHdc(m.WParam);
            DrawPlaceholder(g);
        }
    }
}

/// <summary>
/// Native Windows visual-style button (<see cref="FlatStyle.Standard"/>) with a crisp DPI-scaled left
/// color swatch chip (or mini checkerboard for transparent), keeping rounded OS corners, hover, and disabled states intact.
/// </summary>
internal sealed class ColorSwatchButton : Button
{
    private readonly float _dpi;
    private Color _swatchColor = Color.FromArgb(15, 23, 42);
    private bool _showTransparentPattern;

    public ColorSwatchButton(float dpi)
    {
        _dpi = dpi;
        UseVisualStyleBackColor = true;
        TextAlign = ContentAlignment.MiddleLeft;
        int chipLeft = (int)Math.Round(9 * dpi);
        int chipSize = Math.Max(10, (int)Math.Round(11 * dpi));
        int gap = (int)Math.Round(6 * dpi);
        Padding = new Padding(chipLeft + chipSize + gap, 0, 4, 0);
    }

    public void SetSwatch(Color color, string label, bool showTransparentPattern = false)
    {
        _swatchColor = color;
        _showTransparentPattern = showTransparentPattern;
        Text = label;
        Invalidate();
    }

    protected override void OnPaint(PaintEventArgs pevent)
    {
        base.OnPaint(pevent);
        var g = pevent.Graphics;
        int chipSize = Math.Max(10, (int)Math.Round(11 * _dpi));
        int chipX = (int)Math.Round(9 * _dpi);
        int chipY = (Height - chipSize) / 2;
        var chipRect = new Rectangle(chipX, chipY, chipSize, chipSize);

        if (_showTransparentPattern)
        {
            int half = Math.Max(3, chipSize / 2);
            using var brLight = new SolidBrush(Color.White);
            using var brDark = new SolidBrush(Color.FromArgb(203, 213, 225));
            g.FillRectangle(brLight, chipRect);
            g.FillRectangle(brDark, chipX + half, chipY, chipSize - half, half);
            g.FillRectangle(brDark, chipX, chipY + half, half, chipSize - half);
        }
        else
        {
            using var br = new SolidBrush(_swatchColor);
            g.FillRectangle(br, chipRect);
        }

        using var pen = new Pen(Enabled ? SystemColors.ControlDarkDark : SystemColors.ControlDark);
        g.DrawRectangle(pen, chipRect);
    }
}

/// <summary>
/// Interactive double-buffered 2D preview canvas supporting checkerboard/light/dark backdrops,
/// hover halos, single-atom click, double-click ring selection, and marquee drag selection.
/// </summary>
internal sealed class PreviewCanvasPanel : Panel
{
    private readonly float _dpi;
    private Image? _image;
    private InteractivePreviewMap? _map;
    private PreviewBackdrop _backdrop = PreviewBackdrop.Checkerboard;
    private string? _statusOverlay;

    private int _hoverAtomIndex = -1;
    private bool _isMouseDown;
    private bool _isDragging;
    private bool _suppressNextMouseUp;
    private Point _dragStart;
    private Point _dragCurrent;

    public event Action<int>? AtomClicked;
    public event Action<int, bool>? AtomDoubleClicked;
    public event Action<List<int>, bool>? AtomsMarqueeSelected;

    public PreviewCanvasPanel(float dpi)
    {
        _dpi = dpi;
        DoubleBuffered = true;
        ResizeRedraw = true;
        BorderStyle = BorderStyle.FixedSingle;
    }

    public PreviewBackdrop Backdrop
    {
        get => _backdrop;
        set { if (_backdrop != value) { _backdrop = value; Invalidate(); } }
    }

    public void SetPreviewImage(Image? image, InteractivePreviewMap? map = null, string? statusOverlay = null)
    {
        var prev = _image;
        _image = image;
        _map = map;
        _statusOverlay = statusOverlay;
        _hoverAtomIndex = -1;
        prev?.Dispose();
        Cursor = _map != null ? Cursors.Cross : Cursors.Default;
        Invalidate();
    }

    private bool TryGetImageTransform(out float drawX, out float drawY, out float scale)
    {
        drawX = 0;
        drawY = 0;
        scale = 1f;
        if (_image == null || _image.Width <= 0 || _image.Height <= 0)
            return false;

        var rect = ClientRectangle;
        if (rect.Width <= 0 || rect.Height <= 0)
            return false;

        const int pad = 12;
        float availW = Math.Max(16, rect.Width - pad * 2);
        float availH = Math.Max(16, rect.Height - pad * 2);
        scale = Math.Min(availW / _image.Width, availH / _image.Height);
        scale = Math.Min(scale, 1.5f);
        float drawW = _image.Width * scale;
        float drawH = _image.Height * scale;
        drawX = (rect.Width - drawW) * 0.5f;
        drawY = (rect.Height - drawH) * 0.5f;
        return true;
    }

    private int HitTestCanvasPoint(Point pt)
    {
        if (_map == null || !TryGetImageTransform(out var drawX, out var drawY, out var scale))
            return -1;

        var imgPt = new PointF((pt.X - drawX) / scale, (pt.Y - drawY) / scale);
        float radiusImg = Math.Max(10f, (15f * _dpi) / scale);
        return _map.HitTestAtom(imgPt, radiusImg);
    }

    private RectangleF GetCanvasMarqueeRect()
    {
        float x1 = Math.Min(_dragStart.X, _dragCurrent.X);
        float y1 = Math.Min(_dragStart.Y, _dragCurrent.Y);
        float x2 = Math.Max(_dragStart.X, _dragCurrent.X);
        float y2 = Math.Max(_dragStart.Y, _dragCurrent.Y);
        return new RectangleF(x1, y1, x2 - x1, y2 - y1);
    }

    private List<int> GetAtomsInCurrentMarquee()
    {
        if (_map == null || !TryGetImageTransform(out var drawX, out var drawY, out var scale))
            return new List<int>();

        var r = GetCanvasMarqueeRect();
        var imgRect = new RectangleF(
            (r.X - drawX) / scale,
            (r.Y - drawY) / scale,
            r.Width / scale,
            r.Height / scale);
        return _map.HitTestAtomsInRect(imgRect);
    }

    protected override void OnMouseDown(MouseEventArgs e)
    {
        base.OnMouseDown(e);
        if (e.Button != MouseButtons.Left || _map == null)
            return;

        _isMouseDown = true;
        _isDragging = false;
        _dragStart = e.Location;
        _dragCurrent = e.Location;
        Capture = true;
    }

    protected override void OnMouseMove(MouseEventArgs e)
    {
        base.OnMouseMove(e);
        if (_map == null) return;

        if (_isMouseDown)
        {
            _dragCurrent = e.Location;
            int dx = Math.Abs(_dragCurrent.X - _dragStart.X);
            int dy = Math.Abs(_dragCurrent.Y - _dragStart.Y);
            if (!_isDragging && (dx >= 5 || dy >= 5))
            {
                _isDragging = true;
                _hoverAtomIndex = -1;
                Cursor = Cursors.Cross;
            }
            if (_isDragging)
                Invalidate();
            return;
        }

        int hit = HitTestCanvasPoint(e.Location);
        if (hit != _hoverAtomIndex)
        {
            _hoverAtomIndex = hit;
            Cursor = hit >= 0 ? Cursors.Hand : Cursors.Cross;
            Invalidate();
        }
    }

    protected override void OnMouseDoubleClick(MouseEventArgs e)
    {
        base.OnMouseDoubleClick(e);
        if (e.Button != MouseButtons.Left || _map == null)
            return;

        _isMouseDown = false;
        _isDragging = false;
        _suppressNextMouseUp = true;
        Capture = false;
        Invalidate();

        int hit = HitTestCanvasPoint(e.Location);
        if (hit >= 0)
        {
            bool additive = (ModifierKeys & Keys.Shift) != 0;
            AtomDoubleClicked?.Invoke(hit, additive);
        }
    }

    protected override void OnMouseUp(MouseEventArgs e)
    {
        base.OnMouseUp(e);
        if (e.Button != MouseButtons.Left)
            return;

        bool wasDragging = _isDragging;
        bool wasMouseDown = _isMouseDown;
        _isMouseDown = false;
        _isDragging = false;
        Capture = false;

        if (_suppressNextMouseUp)
        {
            _suppressNextMouseUp = false;
            Invalidate();
            return;
        }

        if (!wasMouseDown || _map == null)
        {
            Invalidate();
            return;
        }

        if (wasDragging)
        {
            var hits = GetAtomsInCurrentMarquee();
            Invalidate();
            if (hits.Count > 0)
            {
                bool additive = (ModifierKeys & Keys.Shift) != 0;
                AtomsMarqueeSelected?.Invoke(hits, additive);
            }
        }
        else
        {
            int hit = HitTestCanvasPoint(e.Location);
            Invalidate();
            if (hit >= 0)
                AtomClicked?.Invoke(hit);
        }
    }

    protected override void OnMouseLeave(EventArgs e)
    {
        base.OnMouseLeave(e);
        if (!_isDragging && _hoverAtomIndex >= 0)
        {
            _hoverAtomIndex = -1;
            Invalidate();
        }
    }

    protected override void OnPaint(PaintEventArgs e)
    {
        base.OnPaint(e);
        var g = e.Graphics;
        var rect = ClientRectangle;
        if (rect.Width <= 0 || rect.Height <= 0) return;

        if (_backdrop == PreviewBackdrop.White)
        {
            using var br = new SolidBrush(Color.White);
            g.FillRectangle(br, rect);
        }
        else if (_backdrop == PreviewBackdrop.DarkNavy)
        {
            using var br = new SolidBrush(Color.FromArgb(15, 23, 42)); // #0F172A
            g.FillRectangle(br, rect);
        }
        else
        {
            const int cell = 12;
            using var brLight = new SolidBrush(Color.FromArgb(245, 247, 250));
            using var brDark = new SolidBrush(Color.FromArgb(226, 232, 240));
            for (int y = 0; y < rect.Height; y += cell)
            {
                for (int x = 0; x < rect.Width; x += cell)
                {
                    bool alt = ((x / cell) + (y / cell)) % 2 == 1;
                    g.FillRectangle(alt ? brDark : brLight, x, y, cell, cell);
                }
            }
        }

        bool hasTransform = TryGetImageTransform(out var drawX, out var drawY, out var scale);
        if (hasTransform && _image != null)
        {
            float drawW = _image.Width * scale;
            float drawH = _image.Height * scale;
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.SmoothingMode = SmoothingMode.HighQuality;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.DrawImage(_image, drawX, drawY, drawW, drawH);

            // Draw interactive hover halo or real-time marquee drag selection overlay
            if (_map != null)
            {
                float r = Math.Max(7f, 9f * _dpi);
                if (_isDragging)
                {
                    var mr = GetCanvasMarqueeRect();
                    using (var brFill = new SolidBrush(Color.FromArgb(34, 37, 99, 235)))
                    using (var penBox = new Pen(Color.FromArgb(210, 37, 99, 235), 1.5f) { DashStyle = DashStyle.Dash })
                    {
                        g.FillRectangle(brFill, mr);
                        g.DrawRectangle(penBox, mr.X, mr.Y, mr.Width, mr.Height);
                    }

                    var hitSet = new HashSet<int>(GetAtomsInCurrentMarquee());
                    if (hitSet.Count > 0)
                    {
                        using var brAtom = new SolidBrush(Color.FromArgb(90, 37, 99, 235));
                        using var penAtom = new Pen(Color.FromArgb(220, 37, 99, 235), 1.6f);
                        foreach (var a in _map.Atoms)
                        {
                            if (!hitSet.Contains(a.Index)) continue;
                            float cx = drawX + a.ImageX * scale;
                            float cy = drawY + a.ImageY * scale;
                            g.FillEllipse(brAtom, cx - r, cy - r, r * 2, r * 2);
                            g.DrawEllipse(penAtom, cx - r, cy - r, r * 2, r * 2);
                        }
                    }
                }
                else if (_hoverAtomIndex >= 0)
                {
                    foreach (var a in _map.Atoms)
                    {
                        if (a.Index != _hoverAtomIndex) continue;
                        float cx = drawX + a.ImageX * scale;
                        float cy = drawY + a.ImageY * scale;
                        using var brAtom = new SolidBrush(Color.FromArgb(65, 37, 99, 235));
                        using var penAtom = new Pen(Color.FromArgb(200, 37, 99, 235), 1.5f);
                        g.FillEllipse(brAtom, cx - r, cy - r, r * 2, r * 2);
                        g.DrawEllipse(penAtom, cx - r, cy - r, r * 2, r * 2);
                        break;
                    }
                }
            }
        }

        if (!string.IsNullOrEmpty(_statusOverlay))
        {
            using var brBg = new SolidBrush(Color.FromArgb(215, 30, 41, 59));
            using var brText = new SolidBrush(Color.White);
            var sz = g.MeasureString(_statusOverlay, Font, rect.Width - 24);
            var box = new RectangleF(
                (rect.Width - sz.Width) * 0.5f - 10,
                (rect.Height - sz.Height) * 0.5f - 6,
                sz.Width + 20,
                sz.Height + 12);
            g.FillRectangle(brBg, box);
            g.DrawString(_statusOverlay, Font, brText, new RectangleF(box.X + 10, box.Y + 6, sz.Width + 2, sz.Height + 2));
        }
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _image?.Dispose();
            _image = null;
            _map = null;
        }
        base.Dispose(disposing);
    }
}
