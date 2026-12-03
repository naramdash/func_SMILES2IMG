using System;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Windows.Forms;
using Smiles2Img.Notifications;
using Smiles2Img.Rendering;

namespace Smiles2Img.Editor;

/// <summary>
/// Standard Windows Forms dialog displaying molecular properties, 2D structure preview,
/// and individual or spreadsheet-ready summary copy actions.
/// </summary>
public sealed class MoleculeInfoDialog : Form
{
    private static MoleculeSummaryFormat _lastUsedFormat = MoleculeSummaryFormat.ExcelTsvWithHeader;

    private static readonly (MoleculeSummaryFormat Format, string Label, string DisplayName)[] SummaryFormats =
    [
        (MoleculeSummaryFormat.ExcelTsvWithHeader, "Excel Table (With Header)", "Excel Table with Headers"),
        (MoleculeSummaryFormat.ExcelTsvRow, "Excel Row (TSV)", "Excel TSV Row"),
        (MoleculeSummaryFormat.MultiLine, "Multi-Line List", "Multi-Line List"),
        (MoleculeSummaryFormat.MarkdownTable, "Markdown Table", "Markdown Table"),
        (MoleculeSummaryFormat.Json, "JSON", "JSON"),
        (MoleculeSummaryFormat.CompactOneLine, "Compact Summary", "Compact Summary")
    ];

    private readonly MoleculeInfo _info;
    private readonly Label _lblStatus;
    private readonly Timer _rowResetTimer;
    private readonly ContextMenuStrip _rowMenu;
    private readonly ContextMenuStrip? _previewMenu;
    private readonly ToolTip _toolTip = new();
    private readonly System.Collections.Generic.List<Font> _ownedFonts = new();
    private Image? _previewImage;
    private int _copiedRowIndex = -1;

    public MoleculeInfoDialog(MoleculeInfo info, string? title = null)
    {
        _info = info ?? throw new ArgumentNullException(nameof(info));

        bool isCompactEntity = _info.IsReaction || _info.IsMacromolecule || _info.HasQueryOrDummyAtoms;
        float dpiScale = DialogHelper.ConfigureStandardForm(
            this,
            title ?? "Molecule Info & Chemical Properties",
            UiIcons.MoleculeInfoIcon,
            baseWidth: 1040,
            baseHeight: isCompactEntity ? 420 : 620,
            minWidth: 680,
            minHeight: isCompactEntity ? 340 : 480);

        int pad = (int)(14 * dpiScale);
        int btnH = Math.Max(28, (int)(28 * dpiScale));

        string heading = !string.IsNullOrWhiteSpace(_info.SubstanceName)
            ? _info.SubstanceName
            : (!string.IsNullOrWhiteSpace(_info.Formula) ? _info.Formula : (_info.HasQueryOrDummyAtoms ? "Query / R-group Structure" : "Chemical Structure"));
        string subheading;
        if (_info.IsReaction)
        {
            subheading = "Reaction Structure (Indigo Engine)";
        }
        else if (_info.IsMacromolecule)
        {
            subheading = $"{_info.IupacName}  ·  Macromolecular Complex";
        }
        else if (_info.HasQueryOrDummyAtoms)
        {
            subheading = "Query / R-group Structure (quantitative descriptors N/A)";
        }
        else
        {
            var subParts = new System.Collections.Generic.List<string>(5);
            if (!string.IsNullOrWhiteSpace(_info.Formula)) subParts.Add(_info.Formula);
            if (_info.MolecularWeight > 0) subParts.Add($"MW {_info.MolecularWeight.ToString("F2", CultureInfo.InvariantCulture)} g/mol");
            if (_info.HasLogP) subParts.Add($"LogP {_info.LogP.ToString("F2", CultureInfo.InvariantCulture)}");
            if (_info.HasTpsa) subParts.Add($"TPSA {_info.Tpsa.ToString("F1", CultureInfo.InvariantCulture)} Å²");
            if (!string.IsNullOrEmpty(_info.Smiles) && _info.Smiles.IndexOf('.') >= 0)
            {
                int fragmentCount = _info.Smiles.Split(new[] { '.' }, StringSplitOptions.RemoveEmptyEntries).Length;
                if (fragmentCount > 1)
                    subParts.Add($"Multi-component ({fragmentCount} fragments incl. salt/counterion)");
            }
            subheading = subParts.Count > 0 ? string.Join("  ·  ", subParts) : "Chemical Structure";
        }

        PictureBox? picPreview = null;
        _previewImage = TryRenderPreview(_info);
        if (_previewImage != null)
        {
            picPreview = new PictureBox
            {
                Image = _previewImage,
                Size = new Size((int)(112 * dpiScale), (int)(72 * dpiScale)),
                SizeMode = PictureBoxSizeMode.Zoom,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = Color.White,
                Cursor = Cursors.Hand,
                Margin = new Padding((int)(12 * dpiScale), 0, 0, 0)
            };

            _toolTip.SetToolTip(picPreview, "Click or right-click to copy 2D preview as Vector SVG or PNG Image");
            _previewMenu = new ContextMenuStrip();
            _previewMenu.Items.Add("Copy 2D Preview as Vector SVG", null, (_, _) => CopyPreviewAsSvg());
            _previewMenu.Items.Add("Copy 2D Preview as PNG Image", null, (_, _) => CopyPreviewAsPng());
            picPreview.ContextMenuStrip = _previewMenu;
            picPreview.Click += (_, _) => _previewMenu.Show(picPreview, new Point(0, picPreview.Height));
        }

        var headerContainer = DialogHelper.CreateHeaderStrip(dpiScale, heading, subheading, rightVisual: picPreview);

        _lblStatus = new Label
        {
            Text = "Double-click any row, click Copy, or press Ctrl+C / Enter to copy a value.",
            UseMnemonic = false,
            ForeColor = SystemColors.GrayText,
            Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.MiddleLeft,
            AutoEllipsis = true,
            Margin = new Padding(0, 0, (int)(10 * dpiScale), 0)
        };

        var actionFlow = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Anchor = AnchorStyles.Right,
            Margin = Padding.Empty
        };

        var cboFormat = new ComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Width = (int)(188 * dpiScale),
            Margin = new Padding(0, 1, (int)(6 * dpiScale), 0)
        };
        foreach (var (_, label, _) in SummaryFormats)
            cboFormat.Items.Add(label);
        cboFormat.SelectedIndex = Math.Max(0, Array.FindIndex(SummaryFormats, f => f.Format == _lastUsedFormat));
        cboFormat.SelectedIndexChanged += (_, _) =>
        {
            if (cboFormat.SelectedIndex >= 0 && cboFormat.SelectedIndex < SummaryFormats.Length)
                _lastUsedFormat = SummaryFormats[cboFormat.SelectedIndex].Format;
        };

        var btnCopyAll = DialogHelper.CreateStandardButton("Copy All", (int)(92 * dpiScale), btnH, new Padding(0, 0, (int)(8 * dpiScale), 0));
        var btnClose = DialogHelper.CreateStandardButton("Close", (int)(84 * dpiScale), btnH);
        btnClose.DialogResult = DialogResult.OK;
        btnClose.Click += (_, _) => Close();

        actionFlow.Controls.Add(cboFormat);
        actionFlow.Controls.Add(btnCopyAll);
        actionFlow.Controls.Add(btnClose);

        var bottomContainer = DialogHelper.CreateBottomActionBar(dpiScale, _lblStatus, actionFlow);

        // 3. Standard DataGridView (no owner-draw CellPainting, clean wrapped rows)
        var contentHost = new Panel
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(pad, (int)(10 * dpiScale), pad, (int)(8 * dpiScale))
        };

        var dgv = new DataGridView
        {
            Dock = DockStyle.Fill,
            BackgroundColor = SystemColors.Window,
            BorderStyle = BorderStyle.FixedSingle,
            RowHeadersVisible = false,
            ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false,
            AllowUserToOrderColumns = false,
            MultiSelect = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            AutoGenerateColumns = false,
            AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells,
            ShowCellToolTips = true
        };
        dgv.ColumnHeadersDefaultCellStyle.Padding = new Padding(6, 5, 6, 5);

        var colIcon = new DataGridViewImageColumn
        {
            Name = "Icon",
            HeaderText = "",
            Width = Math.Max(34, (int)(34 * dpiScale)),
            ImageLayout = DataGridViewImageCellLayout.Normal,
            ReadOnly = true,
            Resizable = DataGridViewTriState.False,
            SortMode = DataGridViewColumnSortMode.NotSortable
        };
        colIcon.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter;

        var colProp = new DataGridViewTextBoxColumn
        {
            Name = "Property",
            HeaderText = "Property",
            Width = Math.Max(165, (int)(175 * dpiScale)),
            ReadOnly = true,
            SortMode = DataGridViewColumnSortMode.NotSortable
        };
        var propBoldFont = new Font(Font, FontStyle.Bold);
        var codeFont = new Font("Consolas", 8.5f, FontStyle.Regular);
        _ownedFonts.Add(propBoldFont);
        _ownedFonts.Add(codeFont);

        colProp.DefaultCellStyle.Padding = new Padding(6, 5, 6, 5);
        colProp.DefaultCellStyle.Font = propBoldFont;

        var colVal = new DataGridViewTextBoxColumn
        {
            Name = "Value",
            HeaderText = "Value",
            AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
            ReadOnly = true,
            SortMode = DataGridViewColumnSortMode.NotSortable
        };
        colVal.DefaultCellStyle.Padding = new Padding(6, 5, 8, 5);
        colVal.DefaultCellStyle.WrapMode = DataGridViewTriState.True;

        var colAction = new DataGridViewButtonColumn
        {
            Name = "Action",
            HeaderText = "",
            Width = Math.Max(76, (int)(78 * dpiScale)),
            UseColumnTextForButtonValue = false,
            FlatStyle = FlatStyle.Standard,
            Resizable = DataGridViewTriState.False,
            SortMode = DataGridViewColumnSortMode.NotSortable
        };
        colAction.DefaultCellStyle.Padding = new Padding(4, 3, 4, 3);

        dgv.Columns.AddRange(colIcon, colProp, colVal, colAction);

        void AddPropertyRow(string propertyName, string displayValue, string copyPayload, bool isCode = false)
        {
            var icon = UiIcons.GetPropertyIcon(propertyName, dpiScale);
            bool hasPayload = !string.IsNullOrWhiteSpace(copyPayload);
            int rowIdx = dgv.Rows.Add(icon, propertyName, string.IsNullOrWhiteSpace(displayValue) ? "—" : displayValue, hasPayload ? "Copy" : "");
            var row = dgv.Rows[rowIdx];
            row.Tag = (PropertyName: propertyName, Payload: copyPayload);

            if (!hasPayload)
                row.Cells[colAction.Index] = new DataGridViewTextBoxCell { Value = "" };

            if (isCode)
                row.Cells[colVal.Index].Style.Font = codeFont;

            if (!string.IsNullOrWhiteSpace(displayValue) && displayValue != "—")
                row.Cells[colVal.Index].ToolTipText = $"{propertyName}: {displayValue}\nDouble-click or press Ctrl+C to copy";
        }

        string nameVal = !string.IsNullOrWhiteSpace(_info.CompoundName) ? _info.CompoundName : "(Unregistered or hypothetical compound)";
        AddPropertyRow("Substance Name", nameVal, _info.CompoundName);

        if (!string.IsNullOrWhiteSpace(_info.IupacName) && !string.Equals(_info.IupacName, _info.CompoundName, StringComparison.OrdinalIgnoreCase))
            AddPropertyRow("IUPAC Name", _info.IupacName, _info.IupacName);

        if (!_info.IsReaction && !_info.HasQueryOrDummyAtoms)
        {
            if (_info.MolecularWeight > 0)
            {
                string mwText = _info.MolecularWeight.ToString("F2", CultureInfo.InvariantCulture);
                AddPropertyRow("Molecular Weight", $"{mwText} g/mol", mwText);
            }
            else if (!_info.IsMacromolecule)
                AddPropertyRow("Molecular Weight", "—", "");

            if (!string.IsNullOrWhiteSpace(_info.Formula) || !_info.IsMacromolecule)
                AddPropertyRow("Chemical Formula", _info.Formula, _info.Formula);

            if (!_info.IsMacromolecule)
            {
                if (_info.ExactMass > 0)
                {
                    string exactMassText = _info.ExactMass.ToString("F4", CultureInfo.InvariantCulture);
                    AddPropertyRow("Monoisotopic Mass", exactMassText, exactMassText);
                }

                if (_info.HasLogP || _info.HasTpsa)
                {
                    string logPDisplay = _info.HasLogP ? $"LogP: {_info.LogP.ToString("F2", CultureInfo.InvariantCulture)}" : "LogP: —";
                    string tpsaDisplay = _info.HasTpsa ? $"TPSA: {_info.Tpsa.ToString("F1", CultureInfo.InvariantCulture)} Å²" : "TPSA: —";
                    var copyParts = new System.Collections.Generic.List<string>(2);
                    if (_info.HasLogP) copyParts.Add($"LogP: {_info.LogP.ToString("F2", CultureInfo.InvariantCulture)}");
                    if (_info.HasTpsa) copyParts.Add($"TPSA: {_info.Tpsa.ToString("F1", CultureInfo.InvariantCulture)}");
                    AddPropertyRow("LogP / TPSA", $"{logPDisplay}   |   {tpsaDisplay}", string.Join(", ", copyParts));
                }
                else
                {
                    AddPropertyRow("LogP / TPSA", "LogP: —   |   TPSA: —", "");
                }

                AddPropertyRow("Rings & Aromaticity",
                    $"Rings: {_info.RingCount} (Aromatic: {_info.AromaticRingCount})   |   Heavy Atoms: {_info.HeavyAtomCount}",
                    $"Rings={_info.RingCount}, AromaticRings={_info.AromaticRingCount}, HeavyAtoms={_info.HeavyAtomCount}");
                string fsp3Text = _info.Fsp3.ToString("F2", CultureInfo.InvariantCulture);
                AddPropertyRow("3D Complexity (Fsp3)",
                    $"Fsp3: {fsp3Text}",
                    fsp3Text);
            }
        }

        AddPropertyRow("Canonical SMILES", _info.Smiles, _info.Smiles, isCode: true);
        if (!string.IsNullOrWhiteSpace(_info.InChI))
            AddPropertyRow("InChI", _info.InChI, _info.InChI, isCode: true);
        if (!string.IsNullOrWhiteSpace(_info.InChIKey))
            AddPropertyRow("InChIKey", _info.InChIKey, _info.InChIKey, isCode: true);

        _rowResetTimer = new Timer { Interval = 1200 };
        _rowResetTimer.Tick += (_, _) =>
        {
            _rowResetTimer.Stop();
            if (!dgv.IsDisposed && _copiedRowIndex >= 0 && _copiedRowIndex < dgv.Rows.Count)
            {
                if (dgv.Rows[_copiedRowIndex].Cells[colAction.Index] is DataGridViewButtonCell)
                    dgv.Rows[_copiedRowIndex].Cells[colAction.Index].Value = "Copy";
            }
            _copiedRowIndex = -1;
        };

        void ShowClipboardFailedStatus()
        {
            _lblStatus.ForeColor = Color.FromArgb(185, 28, 28);
            _lblStatus.Text = "Clipboard is busy — please try copying again.";
        }

        void ExecuteSummaryCopy(MoleculeSummaryFormat format)
        {
            _lastUsedFormat = format;
            int idx = Array.FindIndex(SummaryFormats, f => f.Format == format);
            if (idx >= 0 && cboFormat.SelectedIndex != idx)
                cboFormat.SelectedIndex = idx;

            string text = _info.FormatClipboardSummary(format);
            string? html = _info.FormatHtmlForSummary(format);
            bool ok = false;
            try { ok = SafeClipboard.SetTextAndHtml(text, html); } catch { }
            if (!ok)
            {
                ShowClipboardFailedStatus();
                return;
            }

            string displayName = idx >= 0 ? SummaryFormats[idx].DisplayName : "Summary";
            _lblStatus.ForeColor = Color.FromArgb(22, 101, 52);
            _lblStatus.Text = $"Copied {displayName} to clipboard.";
            MoleculeNotification.NotifyCopied($"Molecule Info ({displayName})", _info.SubstanceName ?? _info.Formula ?? "All properties");
        }

        void CopyRow(int rowIndex)
        {
            if (rowIndex < 0 || rowIndex >= dgv.Rows.Count) return;
            if (dgv.Rows[rowIndex].Tag is not (string propName, string payload) || string.IsNullOrEmpty(payload))
                return;

            bool ok = false;
            try { ok = SafeClipboard.SetText(payload); } catch { }
            if (!ok)
            {
                ShowClipboardFailedStatus();
                return;
            }

            if (_copiedRowIndex >= 0 && _copiedRowIndex < dgv.Rows.Count &&
                dgv.Rows[_copiedRowIndex].Cells[colAction.Index] is DataGridViewButtonCell)
            {
                dgv.Rows[_copiedRowIndex].Cells[colAction.Index].Value = "Copy";
            }

            if (dgv.Rows[rowIndex].Cells[colAction.Index] is DataGridViewButtonCell)
            {
                dgv.Rows[rowIndex].Cells[colAction.Index].Value = "Copied";
                _copiedRowIndex = rowIndex;
                _rowResetTimer.Stop();
                _rowResetTimer.Start();
            }

            _lblStatus.ForeColor = Color.FromArgb(22, 101, 52);
            _lblStatus.Text = $"Copied {propName} to clipboard.";
            MoleculeNotification.NotifyCopied($"Molecule Info ({propName})", payload);
        }

        btnCopyAll.Click += (_, _) => ExecuteSummaryCopy(_lastUsedFormat);

        dgv.CellContentClick += (_, e) =>
        {
            if (e.RowIndex >= 0 && e.ColumnIndex == colAction.Index)
                CopyRow(e.RowIndex);
        };
        dgv.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex >= 0)
                CopyRow(e.RowIndex);
        };
        dgv.KeyDown += (_, e) =>
        {
            if (((e.Control && e.KeyCode == Keys.C) || e.KeyCode == Keys.Enter || e.KeyCode == Keys.Space) &&
                dgv.CurrentRow != null)
            {
                CopyRow(dgv.CurrentRow.Index);
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
        };

        _rowMenu = new ContextMenuStrip();
        _rowMenu.Items.Add("Copy Value", null, (_, _) =>
        {
            if (dgv.CurrentRow != null) CopyRow(dgv.CurrentRow.Index);
        });
        _rowMenu.Items.Add("Copy Property & Value", null, (_, _) =>
        {
            if (dgv.CurrentRow?.Tag is (string propName, string payload) && !string.IsNullOrEmpty(payload))
            {
                string combined = $"{propName}: {payload}";
                bool ok = false;
                try { ok = SafeClipboard.SetText(combined); } catch { }
                if (!ok)
                {
                    ShowClipboardFailedStatus();
                    return;
                }
                _lblStatus.ForeColor = Color.FromArgb(22, 101, 52);
                _lblStatus.Text = $"Copied {propName} with label to clipboard.";
                MoleculeNotification.NotifyCopied("Molecule Property", combined);
            }
        });
        _rowMenu.Items.Add(new ToolStripSeparator());
        foreach (var (fmt, label, _) in SummaryFormats)
        {
            var captured = fmt;
            _rowMenu.Items.Add($"Copy All ({label})", null, (_, _) => ExecuteSummaryCopy(captured));
        }

        dgv.CellMouseDown += (_, e) =>
        {
            if (e.Button == MouseButtons.Right && e.RowIndex >= 0)
            {
                dgv.ClearSelection();
                dgv.Rows[e.RowIndex].Selected = true;
                dgv.CurrentCell = dgv.Rows[e.RowIndex].Cells[Math.Max(0, e.ColumnIndex)];
                _rowMenu.Show(Cursor.Position);
            }
        };

        contentHost.Controls.Add(dgv);

        Shown += (_, _) => dgv.ClearSelection();

        Controls.Add(contentHost);
        Controls.Add(bottomContainer);
        Controls.Add(headerContainer);

        CancelButton = btnClose;
    }

    private void CopyPreviewAsSvg()
    {
        try
        {
            var svg = MoleculeRenderer.RenderSvg(_info.Smiles, RenderOptions.Default);
            if (!string.IsNullOrEmpty(svg) && SvgClipboardHelper.CopySvgToClipboard(svg))
            {
                _lblStatus.ForeColor = Color.FromArgb(22, 101, 52);
                _lblStatus.Text = "Copied 2D structure preview as Vector SVG.";
                MoleculeNotification.NotifyCopied("Vector SVG", _info.SubstanceName ?? _info.Formula ?? "Structure preview");
                return;
            }
        }
        catch { }

        _lblStatus.ForeColor = Color.FromArgb(185, 28, 28);
        _lblStatus.Text = "Could not copy Vector SVG to clipboard.";
    }

    private void CopyPreviewAsPng()
    {
        try
        {
            var pngBytes = MoleculeRenderer.Render(_info.Smiles, new RenderOptions { Background = "white" });
            using var ms = new MemoryStream(pngBytes);
            using var img = Image.FromStream(ms);
            if (SafeClipboard.SetImage(img))
            {
                _lblStatus.ForeColor = Color.FromArgb(22, 101, 52);
                _lblStatus.Text = "Copied 2D structure preview as PNG Image.";
                MoleculeNotification.NotifyCopied("PNG Image", _info.SubstanceName ?? _info.Formula ?? "Structure preview");
                return;
            }
        }
        catch { }

        _lblStatus.ForeColor = Color.FromArgb(185, 28, 28);
        _lblStatus.Text = "Could not copy PNG image to clipboard.";
    }

    private static Image? TryRenderPreview(MoleculeInfo info)
    {
        if (info.IsReaction || info.IsMacromolecule || string.IsNullOrWhiteSpace(info.Smiles))
            return null;

        try
        {
            var png = MoleculeRenderer.Render(info.Smiles, new RenderOptions { Background = "white", BondLength = 48.0 });
            if (png is not { Length: > 0 }) return null;
            using var ms = new MemoryStream(png);
            using var temp = Image.FromStream(ms);
            return new Bitmap(temp);
        }
        catch
        {
            return null;
        }
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _rowResetTimer.Dispose();
            _rowMenu.Dispose();
            _previewMenu?.Dispose();
            _toolTip.Dispose();
            foreach (var font in _ownedFonts)
                font.Dispose();
            _ownedFonts.Clear();
            _previewImage?.Dispose();
            _previewImage = null;
        }
        base.Dispose(disposing);
    }

    public static void ShowModal(MoleculeInfo info, string? title = null, IWin32Window? owner = null)
    {
        if (info == null) return;
        DialogHelper.RunOnStaThread(owner, winOwner =>
        {
            using var dlg = new MoleculeInfoDialog(info, title);
            DialogHelper.ShowModalDialog(dlg, winOwner);
        });
    }
}
