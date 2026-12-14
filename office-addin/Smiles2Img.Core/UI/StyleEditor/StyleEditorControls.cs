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
/// atom &amp; bond hover halos, instant pending-selection feedback, single-atom/bond click,
/// double-click ring toggle, and Shift/Alt marquee drag selection.
/// </summary>
internal sealed class PreviewCanvasPanel : Panel
{
    private readonly float _dpi;
    private Image? _image;
    private InteractivePreviewMap? _map;
    private Bitmap? _checkerTile;
    private TextureBrush? _checkerBrush;
    private PreviewBackdrop _backdrop = PreviewBackdrop.Checkerboard;
    private string? _statusOverlay;

    private int _hoverAtomIndex = -1;
    private PreviewBondInfo? _hoverBond;
    private HashSet<int>? _pendingSelectedAtoms;
    private bool _isMouseDown;
    private bool _isDragging;
    private bool _suppressNextMouseUp;
    private Point _dragStart;
    private Point _dragCurrent;

    public event Action<int>? AtomClicked;
    public event Action<int, int>? BondClicked;
    public event Action<int, CanvasSelectionOp>? AtomDoubleClicked;
    public event Action<List<int>, CanvasSelectionOp>? AtomsMarqueeSelected;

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

    public void SetPendingSelection(IEnumerable<int>? atomIndices)
    {
        _pendingSelectedAtoms = atomIndices != null ? new HashSet<int>(atomIndices) : null;
        Invalidate();
    }

    public void SetPreviewImage(Image? image, InteractivePreviewMap? map = null, string? statusOverlay = null)
    {
        var prev = _image;
        _image = image;
        _map = map;
        _statusOverlay = statusOverlay;
        _hoverAtomIndex = -1;
        _hoverBond = null;
        _pendingSelectedAtoms = null;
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
        float radiusImg = Math.Max(10f, (14f * _dpi) / scale);
        return _map.HitTestAtom(imgPt, radiusImg);
    }

    private PreviewBondInfo? HitTestCanvasBond(Point pt)
    {
        if (_map == null || !TryGetImageTransform(out var drawX, out var drawY, out var scale))
            return null;

        var imgPt = new PointF((pt.X - drawX) / scale, (pt.Y - drawY) / scale);
        float distImg = Math.Max(7f, (9f * _dpi) / scale);
        return _map.HitTestBond(imgPt, distImg);
    }

    private static CanvasSelectionOp GetModifierSelectionOp()
    {
        if ((ModifierKeys & Keys.Alt) != 0)
            return CanvasSelectionOp.Remove;
        if ((ModifierKeys & Keys.Shift) != 0)
            return CanvasSelectionOp.Add;
        return CanvasSelectionOp.Replace;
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
                _hoverBond = null;
                Cursor = Cursors.Cross;
            }
            if (_isDragging)
                Invalidate();
            return;
        }

        int hitAtom = HitTestCanvasPoint(e.Location);
        PreviewBondInfo? hitBond = hitAtom >= 0 ? null : HitTestCanvasBond(e.Location);
        bool bondChanged = !ReferenceEquals(hitBond, _hoverBond);
        if (hitAtom != _hoverAtomIndex || bondChanged)
        {
            _hoverAtomIndex = hitAtom;
            _hoverBond = hitBond;
            Cursor = (hitAtom >= 0 || hitBond != null) ? Cursors.Hand : Cursors.Cross;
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
        if (hit < 0)
        {
            var bond = HitTestCanvasBond(e.Location);
            if (bond != null)
            {
                if (_map.TryGetAtom(bond.AtomA, out var atomA) && atomA.RingIds.Length > 0)
                    hit = bond.AtomA;
                else if (_map.TryGetAtom(bond.AtomB, out var atomB) && atomB.RingIds.Length > 0)
                    hit = bond.AtomB;
            }
        }
        if (hit >= 0)
            AtomDoubleClicked?.Invoke(hit, GetModifierSelectionOp());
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
                AtomsMarqueeSelected?.Invoke(hits, GetModifierSelectionOp());
        }
        else
        {
            int hit = HitTestCanvasPoint(e.Location);
            if (hit >= 0)
            {
                Invalidate();
                AtomClicked?.Invoke(hit);
                return;
            }

            var hitBond = HitTestCanvasBond(e.Location);
            Invalidate();
            if (hitBond != null)
                BondClicked?.Invoke(hitBond.AtomA, hitBond.AtomB);
        }
    }

    protected override void OnMouseCaptureChanged(EventArgs e)
    {
        base.OnMouseCaptureChanged(e);
        if (!Capture && (_isMouseDown || _isDragging))
        {
            _isMouseDown = false;
            _isDragging = false;
            Invalidate();
        }
    }

    protected override void OnMouseLeave(EventArgs e)
    {
        base.OnMouseLeave(e);
        if (!_isDragging && (_hoverAtomIndex >= 0 || _hoverBond != null))
        {
            _hoverAtomIndex = -1;
            _hoverBond = null;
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
            g.FillRectangle(EnsureCheckerBrush(), rect);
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

            // Draw instant pending-selection feedback, real-time marquee overlay, or hover halo
            if (_map != null)
            {
                float r = Math.Max(7f, 9f * _dpi);

                if (_pendingSelectedAtoms != null && _pendingSelectedAtoms.Count > 0 && !_isDragging)
                {
                    DrawSubgraphOverlay(g, _pendingSelectedAtoms, drawX, drawY, scale, r * 0.85f,
                        Color.FromArgb(45, 37, 99, 235), Color.FromArgb(160, 37, 99, 235), 2.5f * _dpi);
                }

                if (_isDragging)
                {
                    bool isRemove = (ModifierKeys & Keys.Alt) != 0;
                    var accent = isRemove ? Color.FromArgb(220, 38, 38) : Color.FromArgb(37, 99, 235);
                    var mr = GetCanvasMarqueeRect();
                    using (var brFill = new SolidBrush(Color.FromArgb(34, accent)))
                    using (var penBox = new Pen(Color.FromArgb(215, accent), 1.5f) { DashStyle = DashStyle.Dash })
                    {
                        g.FillRectangle(brFill, mr);
                        g.DrawRectangle(penBox, mr.X, mr.Y, mr.Width, mr.Height);
                    }

                    var hitSet = new HashSet<int>(GetAtomsInCurrentMarquee());
                    if (hitSet.Count > 0)
                    {
                        DrawSubgraphOverlay(g, hitSet, drawX, drawY, scale, r,
                            Color.FromArgb(90, accent), Color.FromArgb(220, accent), 3.4f * _dpi);
                    }
                }
                else if (_hoverAtomIndex >= 0 && _map.TryGetAtom(_hoverAtomIndex, out var hoveredAtom))
                {
                    float cx = drawX + hoveredAtom.ImageX * scale;
                    float cy = drawY + hoveredAtom.ImageY * scale;
                    bool isSelected = _pendingSelectedAtoms != null
                        ? _pendingSelectedAtoms.Contains(_hoverAtomIndex)
                        : hoveredAtom.IsHighlighted;
                    var hoverAccent = isSelected ? Color.FromArgb(220, 38, 38) : Color.FromArgb(37, 99, 235);
                    using var brAtom = new SolidBrush(Color.FromArgb(65, hoverAccent));
                    using var penAtom = new Pen(Color.FromArgb(210, hoverAccent), 1.6f);
                    g.FillEllipse(brAtom, cx - r, cy - r, r * 2, r * 2);
                    g.DrawEllipse(penAtom, cx - r, cy - r, r * 2, r * 2);
                }
                else if (_hoverBond != null &&
                         _map.TryGetAtom(_hoverBond.AtomA, out var ba) &&
                         _map.TryGetAtom(_hoverBond.AtomB, out var bb))
                {
                    float ax = drawX + ba.ImageX * scale;
                    float ay = drawY + ba.ImageY * scale;
                    float bx = drawX + bb.ImageX * scale;
                    float by = drawY + bb.ImageY * scale;
                    bool bothSelected = _pendingSelectedAtoms != null
                        ? (_pendingSelectedAtoms.Contains(ba.Index) && _pendingSelectedAtoms.Contains(bb.Index))
                        : (ba.IsHighlighted && bb.IsHighlighted);
                    var bondAccent = bothSelected ? Color.FromArgb(220, 38, 38) : Color.FromArgb(37, 99, 235);
                    using var penBond = new Pen(Color.FromArgb(145, bondAccent), Math.Max(4f, 5f * _dpi))
                    {
                        StartCap = LineCap.Round,
                        EndCap = LineCap.Round
                    };
                    g.DrawLine(penBond, ax, ay, bx, by);

                    float er = r * 0.7f;
                    using var brEnd = new SolidBrush(Color.FromArgb(75, bondAccent));
                    using var penEnd = new Pen(Color.FromArgb(200, bondAccent), 1.4f);
                    g.FillEllipse(brEnd, ax - er, ay - er, er * 2, er * 2);
                    g.DrawEllipse(penEnd, ax - er, ay - er, er * 2, er * 2);
                    g.FillEllipse(brEnd, bx - er, by - er, er * 2, er * 2);
                    g.DrawEllipse(penEnd, bx - er, by - er, er * 2, er * 2);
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

    private void DrawSubgraphOverlay(
        Graphics g,
        HashSet<int> atomSet,
        float drawX,
        float drawY,
        float scale,
        float radius,
        Color fillColor,
        Color strokeColor,
        float bondWidth)
    {
        if (_map == null) return;

        if (atomSet.Count >= 2)
        {
            using var penBond = new Pen(Color.FromArgb(135, strokeColor), Math.Max(3f, bondWidth))
            {
                StartCap = LineCap.Round,
                EndCap = LineCap.Round
            };
            foreach (var b in _map.Bonds)
            {
                if (!atomSet.Contains(b.AtomA) || !atomSet.Contains(b.AtomB)) continue;
                if (!_map.TryGetAtom(b.AtomA, out var a) || !_map.TryGetAtom(b.AtomB, out var c)) continue;
                g.DrawLine(penBond,
                    drawX + a.ImageX * scale, drawY + a.ImageY * scale,
                    drawX + c.ImageX * scale, drawY + c.ImageY * scale);
            }
        }

        using var brAtom = new SolidBrush(fillColor);
        using var penAtom = new Pen(strokeColor, 1.6f);
        foreach (var a in _map.Atoms)
        {
            if (!atomSet.Contains(a.Index)) continue;
            float cx = drawX + a.ImageX * scale;
            float cy = drawY + a.ImageY * scale;
            g.FillEllipse(brAtom, cx - radius, cy - radius, radius * 2, radius * 2);
            g.DrawEllipse(penAtom, cx - radius, cy - radius, radius * 2, radius * 2);
        }
    }

    private TextureBrush EnsureCheckerBrush()
    {
        if (_checkerBrush != null) return _checkerBrush;
        const int cell = 12;
        _checkerTile = new Bitmap(cell * 2, cell * 2);
        using (var g = Graphics.FromImage(_checkerTile))
        using (var brLight = new SolidBrush(Color.FromArgb(245, 247, 250)))
        using (var brDark = new SolidBrush(Color.FromArgb(226, 232, 240)))
        {
            g.FillRectangle(brLight, 0, 0, cell * 2, cell * 2);
            g.FillRectangle(brDark, cell, 0, cell, cell);
            g.FillRectangle(brDark, 0, cell, cell, cell);
        }
        _checkerBrush = new TextureBrush(_checkerTile, WrapMode.Tile);
        return _checkerBrush;
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _image?.Dispose();
            _image = null;
            _checkerBrush?.Dispose();
            _checkerBrush = null;
            _checkerTile?.Dispose();
            _checkerTile = null;
            _map = null;
        }
        base.Dispose(disposing);
    }
}
