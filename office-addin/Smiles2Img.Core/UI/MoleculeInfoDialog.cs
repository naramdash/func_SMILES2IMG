using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Threading.Tasks;
using System.Windows.Forms;
using Smiles2Img.Network;
using Smiles2Img.Office;
using Smiles2Img.Rendering;

namespace Smiles2Img.UI;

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
    private readonly string? _documentKey;
    private readonly float _dpiScale;
    private readonly Label _lblStatus;
    private readonly ComboBox _cboFormat;
    private readonly DataGridView _dgv;
    private readonly DataGridViewTextBoxColumn _colVal;
    private readonly DataGridViewButtonColumn _colAction;
    private readonly Font _codeFont;
    private readonly Timer _rowResetTimer;
    private readonly ContextMenuStrip _rowMenu;
    private readonly ContextMenuStrip? _previewMenu;
    private readonly ToolTip _toolTip = new();
    private readonly List<Font> _ownedFonts = new();
    private Image? _previewImage;
    private int _copiedRowIndex = -1;
    private int _nameRowIndex;
    private DataGridViewRow? _casRow;

    public MoleculeInfoDialog(MoleculeInfo info, string? title = null)
    {
        if (info == null) throw new ArgumentNullException(nameof(info));
        // Clone so optional online PubChem/RCSB enrichment never mutates a shared MoleculePropertyCalculator LRU entry.
        _documentKey = NetworkPolicyManager.ActiveDocumentKey;
        _info = CompoundInfoResolver.AttachIdentifiers(info).Clone();

        bool isCompactEntity = _info.IsReaction || _info.IsMacromolecule || _info.HasQueryOrDummyAtoms;
        _dpiScale = DialogHelper.ConfigureStandardForm(
            this,
            title ?? "Molecule Info & Chemical Properties",
            UiIcons.MoleculeInfoIcon,
            baseWidth: 1040,
            baseHeight: isCompactEntity ? 420 : 620,
            minWidth: 680,
            minHeight: isCompactEntity ? 340 : 480);

        int pad = (int)(14 * _dpiScale);
        int btnH = Math.Max(28, (int)(28 * _dpiScale));

        var (heading, subheading) = BuildHeaderText(_info);
        var picPreview = BuildPreviewPictureBox(out _previewMenu);
        var headerContainer = DialogHelper.CreateHeaderStrip(_dpiScale, heading, subheading, rightVisual: picPreview);

        bool canOfferPubChemLookup = _info.CanHaveCasNumber &&
            (string.IsNullOrWhiteSpace(_info.SubstanceName) || string.IsNullOrWhiteSpace(_info.CasNumber));
        bool canOfferPdbLookup = _info.IsMacromolecule &&
                                 !string.IsNullOrWhiteSpace(_info.Smiles) &&
                                 _info.Smiles.StartsWith("PDB:", StringComparison.OrdinalIgnoreCase) &&
                                 _info.CompoundName.StartsWith("PDB ", StringComparison.OrdinalIgnoreCase);

        _lblStatus = BuildStatusLabel(canOfferPubChemLookup, canOfferPdbLookup);
        var bottomContainer = BuildBottomBar(btnH, canOfferPubChemLookup, canOfferPdbLookup, out _cboFormat, out var btnLookupOnline, out var btnClose);

        var contentHost = new Panel
        {
            Dock = DockStyle.Fill,
            Padding = new Padding(pad, (int)(10 * _dpiScale), pad, (int)(8 * _dpiScale))
        };

        _dgv = BuildPropertiesGrid(out _colVal, out _colAction, out _codeFont);
        PopulatePropertyRows(canOfferPubChemLookup);

        _rowResetTimer = new Timer { Interval = 1200 };
        _rowResetTimer.Tick += (_, _) =>
        {
            _rowResetTimer.Stop();
            if (!_dgv.IsDisposed && _copiedRowIndex >= 0 && _copiedRowIndex < _dgv.Rows.Count &&
                _dgv.Rows[_copiedRowIndex].Cells[_colAction.Index] is DataGridViewButtonCell)
            {
                _dgv.Rows[_copiedRowIndex].Cells[_colAction.Index].Value = "Copy";
            }
            _copiedRowIndex = -1;
        };

        if (btnLookupOnline != null)
            btnLookupOnline.Click += async (_, _) => await LookupOnlineAsync(btnLookupOnline, canOfferPdbLookup);

        _rowMenu = BuildRowContextMenu();
        WireGridInteractions();

        contentHost.Controls.Add(_dgv);
        Shown += (_, _) => _dgv.ClearSelection();

        Controls.Add(contentHost);
        Controls.Add(bottomContainer);
        Controls.Add(headerContainer);
        CancelButton = btnClose;
    }

    private static (string Heading, string Subheading) BuildHeaderText(MoleculeInfo info)
    {
        string heading = !string.IsNullOrWhiteSpace(info.SubstanceName)
            ? info.SubstanceName
            : (!string.IsNullOrWhiteSpace(info.Formula) ? info.Formula : (info.HasQueryOrDummyAtoms ? "Query / R-group Structure" : "Chemical Structure"));

        if (info.IsReaction)
            return (heading, "Reaction Structure (Indigo Engine)");
        if (info.IsMacromolecule)
            return (heading, $"{info.IupacName}  ·  Macromolecular Complex");
        if (info.HasQueryOrDummyAtoms)
            return (heading, "Query / R-group Structure (quantitative descriptors N/A)");

        var subParts = new List<string>(5);
        if (!string.IsNullOrWhiteSpace(info.Formula)) subParts.Add(info.Formula);
        if (info.MolecularWeight > 0) subParts.Add($"MW {info.MolecularWeight.ToString("F2", CultureInfo.InvariantCulture)} g/mol");
        if (info.HasLogP) subParts.Add($"LogP {info.LogP.ToString("F2", CultureInfo.InvariantCulture)}");
        if (info.HasTpsa) subParts.Add($"TPSA {info.Tpsa.ToString("F1", CultureInfo.InvariantCulture)} Å²");
        if (!string.IsNullOrEmpty(info.Smiles) && info.Smiles.IndexOf('.') >= 0)
        {
            int fragmentCount = info.Smiles.Split(new[] { '.' }, StringSplitOptions.RemoveEmptyEntries).Length;
            if (fragmentCount > 1)
                subParts.Add($"Multi-component ({fragmentCount} fragments incl. salt/counterion)");
        }
        return (heading, subParts.Count > 0 ? string.Join("  ·  ", subParts) : "Chemical Structure");
    }

    private PictureBox? BuildPreviewPictureBox(out ContextMenuStrip? previewMenu)
    {
        previewMenu = null;
        _previewImage = TryRenderPreview(_info);
        if (_previewImage == null)
            return null;

        var picPreview = new PictureBox
        {
            Image = _previewImage,
            Size = new Size((int)(112 * _dpiScale), (int)(72 * _dpiScale)),
            SizeMode = PictureBoxSizeMode.Zoom,
            BorderStyle = BorderStyle.FixedSingle,
            BackColor = Color.White,
            Cursor = Cursors.Hand,
            Margin = new Padding((int)(12 * _dpiScale), 0, 0, 0)
        };

        _toolTip.SetToolTip(picPreview, "Click or right-click to copy 2D preview as Vector SVG or PNG Image");
        var menu = new ContextMenuStrip();
        menu.Items.Add("Copy 2D Preview as Vector SVG", null, (_, _) => CopyPreviewAsSvg());
        menu.Items.Add("Copy 2D Preview as PNG Image", null, (_, _) => CopyPreviewAsPng());
        picPreview.ContextMenuStrip = menu;
        picPreview.Click += (_, _) => menu.Show(picPreview, new Point(0, picPreview.Height));
        previewMenu = menu;
        return picPreview;
    }

    private Label BuildStatusLabel(bool canOfferPubChemLookup, bool canOfferPdbLookup)
    {
        string defaultStatusText = "Double-click any row, click Copy, or press Ctrl+C / Enter to copy a value.";
        if ((canOfferPubChemLookup || canOfferPdbLookup) && !NetworkPolicyManager.CanUsePubChemForDocument(_documentKey))
        {
            defaultStatusText = NetworkPolicyManager.IsPolicyLocked
                ? $"Offline Mode ({NetworkPolicyManager.PolicyLockReason}) — local properties shown."
                : "Online Lookup is OFF — enable it on the SMILES ribbon to look up names and CAS numbers.";
        }

        return new Label
        {
            Text = defaultStatusText,
            UseMnemonic = false,
            ForeColor = SystemColors.GrayText,
            Dock = DockStyle.Fill,
            TextAlign = ContentAlignment.MiddleLeft,
            AutoEllipsis = true,
            Margin = new Padding(0, 0, (int)(10 * _dpiScale), 0)
        };
    }

    private Control BuildBottomBar(
        int btnH,
        bool canOfferPubChemLookup,
        bool canOfferPdbLookup,
        out ComboBox cboFormat,
        out Button? btnLookupOnline,
        out Button btnClose)
    {
        var actionFlow = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Anchor = AnchorStyles.Right,
            Margin = Padding.Empty
        };

        btnLookupOnline = null;
        if (canOfferPubChemLookup || canOfferPdbLookup)
        {
            string lookupLabel = canOfferPdbLookup ? "Lookup PDB Title" : "Lookup Name && CAS on PubChem";
            btnLookupOnline = DialogHelper.CreateStandardButton(
                lookupLabel,
                (int)((canOfferPdbLookup ? 132 : 204) * _dpiScale),
                btnH,
                new Padding(0, 0, (int)(8 * _dpiScale), 0));
            btnLookupOnline.Name = "btnLookupPubChem";
            bool onlineAllowed = NetworkPolicyManager.CanUsePubChemForDocument(_documentKey);
            btnLookupOnline.Enabled = onlineAllowed;
            _toolTip.SetToolTip(
                btnLookupOnline,
                onlineAllowed
                    ? (canOfferPdbLookup
                        ? "Queries RCSB PDB REST API for macromolecule title and weight"
                        : "Sends SMILES to PubChem to look up missing names and CAS numbers")
                    : NetworkPolicyManager.GetPubChemBlockedMessage("Online lookup", _documentKey));
            actionFlow.Controls.Add(btnLookupOnline);
        }

        cboFormat = new ComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Width = (int)(188 * _dpiScale),
            Margin = new Padding(0, 1, (int)(6 * _dpiScale), 0)
        };
        foreach (var (_, label, _) in SummaryFormats)
            cboFormat.Items.Add(label);
        cboFormat.SelectedIndex = Math.Max(0, Array.FindIndex(SummaryFormats, f => f.Format == _lastUsedFormat));
        var capturedCombo = cboFormat;
        cboFormat.SelectedIndexChanged += (_, _) =>
        {
            if (capturedCombo.SelectedIndex >= 0 && capturedCombo.SelectedIndex < SummaryFormats.Length)
                _lastUsedFormat = SummaryFormats[capturedCombo.SelectedIndex].Format;
        };

        var btnCopyAll = DialogHelper.CreateStandardButton("Copy All", (int)(92 * _dpiScale), btnH, new Padding(0, 0, (int)(8 * _dpiScale), 0));
        btnCopyAll.Click += (_, _) => ExecuteSummaryCopy(_lastUsedFormat);

        btnClose = DialogHelper.CreateStandardButton("Close", (int)(84 * _dpiScale), btnH);
        btnClose.DialogResult = DialogResult.OK;
        btnClose.Click += (_, _) => Close();

        actionFlow.Controls.Add(cboFormat);
        actionFlow.Controls.Add(btnCopyAll);
        actionFlow.Controls.Add(btnClose);

        return DialogHelper.CreateBottomActionBar(_dpiScale, _lblStatus, actionFlow);
    }

    private DataGridView BuildPropertiesGrid(
        out DataGridViewTextBoxColumn colVal,
        out DataGridViewButtonColumn colAction,
        out Font codeFont)
    {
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
            Width = Math.Max(34, (int)(34 * _dpiScale)),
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
            Width = Math.Max(165, (int)(175 * _dpiScale)),
            ReadOnly = true,
            SortMode = DataGridViewColumnSortMode.NotSortable
        };
        var propBoldFont = new Font(Font, FontStyle.Bold);
        codeFont = new Font("Consolas", 8.5f, FontStyle.Regular);
        _ownedFonts.Add(propBoldFont);
        _ownedFonts.Add(codeFont);

        colProp.DefaultCellStyle.Padding = new Padding(6, 5, 6, 5);
        colProp.DefaultCellStyle.Font = propBoldFont;

        colVal = new DataGridViewTextBoxColumn
        {
            Name = "Value",
            HeaderText = "Value",
            AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill,
            ReadOnly = true,
            SortMode = DataGridViewColumnSortMode.NotSortable
        };
        colVal.DefaultCellStyle.Padding = new Padding(6, 5, 8, 5);
        colVal.DefaultCellStyle.WrapMode = DataGridViewTriState.True;

        colAction = new DataGridViewButtonColumn
        {
            Name = "Action",
            HeaderText = "",
            Width = Math.Max(76, (int)(78 * _dpiScale)),
            UseColumnTextForButtonValue = false,
            FlatStyle = FlatStyle.Standard,
            Resizable = DataGridViewTriState.False,
            SortMode = DataGridViewColumnSortMode.NotSortable
        };
        colAction.DefaultCellStyle.Padding = new Padding(4, 3, 4, 3);

        dgv.Columns.AddRange(colIcon, colProp, colVal, colAction);
        return dgv;
    }

    private void AddPropertyRow(string propertyName, string displayValue, string copyPayload, bool isCode = false)
    {
        var icon = UiIcons.GetPropertyIcon(propertyName, _dpiScale);
        bool hasPayload = !string.IsNullOrWhiteSpace(copyPayload);
        int rowIdx = _dgv.Rows.Add(icon, propertyName, string.IsNullOrWhiteSpace(displayValue) ? "—" : displayValue, hasPayload ? "Copy" : "");
        var row = _dgv.Rows[rowIdx];
        row.Tag = (PropertyName: propertyName, Payload: copyPayload);

        if (!hasPayload)
            row.Cells[_colAction.Index] = new DataGridViewTextBoxCell { Value = "" };

        if (isCode)
            row.Cells[_colVal.Index].Style.Font = _codeFont;

        if (!string.IsNullOrWhiteSpace(displayValue) && displayValue != "—")
            row.Cells[_colVal.Index].ToolTipText = $"{propertyName}: {displayValue}\nDouble-click or press Ctrl+C to copy";
    }

    private void PopulatePropertyRows(bool canOfferPubChemLookup)
    {
        string nameVal;
        if (!string.IsNullOrWhiteSpace(_info.SubstanceName))
            nameVal = _info.SubstanceName;
        else if (!canOfferPubChemLookup)
            nameVal = "(Unregistered or hypothetical compound)";
        else if (NetworkPolicyManager.IsPolicyLocked)
            nameVal = "(Offline — disabled by administrator policy)";
        else if (!NetworkPolicyManager.IsOnlineEnabledForDocument(_documentKey))
            nameVal = "(Offline — not in local catalog)";
        else if (!NetworkPolicyManager.AllowPubChemLookup)
            nameVal = "(PubChem Lookup disabled in About -> Network & Privacy)";
        else
            nameVal = "(Not in local catalog — use the PubChem lookup button)";

        AddPropertyRow("Substance Name", nameVal, _info.SubstanceName);
        _nameRowIndex = 0;

        if (!string.IsNullOrWhiteSpace(_info.IupacName) && !string.Equals(_info.IupacName, _info.CompoundName, StringComparison.OrdinalIgnoreCase))
            AddPropertyRow("IUPAC Name", _info.IupacName, _info.IupacName);

        if (_info.CanHaveCasNumber)
        {
            AddPropertyRow("CAS Number", _info.CasNumber, _info.CasNumber);
            _casRow = _dgv.Rows[_dgv.Rows.Count - 1];
        }

        if (!_info.IsReaction && !_info.HasQueryOrDummyAtoms)
        {
            if (_info.MolecularWeight > 0)
            {
                string mwText = _info.MolecularWeight.ToString("F2", CultureInfo.InvariantCulture);
                AddPropertyRow("Molecular Weight", $"{mwText} g/mol", mwText);
            }
            else if (!_info.IsMacromolecule)
            {
                AddPropertyRow("Molecular Weight", "—", "");
            }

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
                    var copyParts = new List<string>(2);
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
                AddPropertyRow("3D Complexity (Fsp3)", $"Fsp3: {fsp3Text}", fsp3Text);
            }
        }

        AddPropertyRow("Canonical SMILES", _info.Smiles, _info.Smiles, isCode: true);
        if (!string.IsNullOrWhiteSpace(_info.InChI))
            AddPropertyRow("InChI", _info.InChI, _info.InChI, isCode: true);
        if (!string.IsNullOrWhiteSpace(_info.InChIKey))
            AddPropertyRow("InChIKey", _info.InChIKey, _info.InChIKey, isCode: true);
    }

    private ContextMenuStrip BuildRowContextMenu()
    {
        var menu = new ContextMenuStrip();
        menu.Items.Add("Copy Value", null, (_, _) =>
        {
            if (_dgv.CurrentRow != null) CopyRow(_dgv.CurrentRow.Index);
        });
        menu.Items.Add("Copy Property & Value", null, (_, _) =>
        {
            if (_dgv.CurrentRow?.Tag is (string propName, string payload) && !string.IsNullOrEmpty(payload))
            {
                string combined = $"{propName}: {payload}";
                bool ok = false;
                try { ok = SafeClipboard.SetText(combined); } catch { }
                if (!ok)
                {
                    SetStatus("Clipboard is busy — please try copying again.", UiTheme.ErrorText);
                    return;
                }
                SetStatus($"Copied {propName} with label to clipboard.", UiTheme.SuccessText);
                MoleculeNotification.NotifyCopied("Molecule Property", combined);
            }
        });
        menu.Items.Add(new ToolStripSeparator());
        foreach (var (fmt, label, _) in SummaryFormats)
        {
            var captured = fmt;
            menu.Items.Add($"Copy All ({label})", null, (_, _) => ExecuteSummaryCopy(captured));
        }
        return menu;
    }

    private void WireGridInteractions()
    {
        _dgv.CellContentClick += (_, e) =>
        {
            if (e.RowIndex >= 0 && e.ColumnIndex == _colAction.Index)
                CopyRow(e.RowIndex);
        };
        _dgv.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex >= 0)
                CopyRow(e.RowIndex);
        };
        _dgv.KeyDown += (_, e) =>
        {
            if (((e.Control && e.KeyCode == Keys.C) || e.KeyCode == Keys.Enter || e.KeyCode == Keys.Space) &&
                _dgv.CurrentRow != null)
            {
                CopyRow(_dgv.CurrentRow.Index);
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
        };
        _dgv.CellMouseDown += (_, e) =>
        {
            if (e.Button == MouseButtons.Right && e.RowIndex >= 0)
            {
                _dgv.ClearSelection();
                _dgv.Rows[e.RowIndex].Selected = true;
                _dgv.CurrentCell = _dgv.Rows[e.RowIndex].Cells[Math.Max(0, e.ColumnIndex)];
                _rowMenu.Show(Cursor.Position);
            }
        };
    }

    private void SetStatus(string text, Color color)
    {
        _lblStatus.ForeColor = color;
        _lblStatus.Text = text;
    }

    private async Task LookupOnlineAsync(Button btnLookupOnline, bool canOfferPdbLookup)
    {
        if (!NetworkPolicyManager.CanUsePubChemForDocument(_documentKey))
        {
            SetStatus(NetworkPolicyManager.GetPubChemBlockedMessage("Online lookup", _documentKey), UiTheme.WarningText);
            return;
        }

        btnLookupOnline.Enabled = false;
        SetStatus(
            canOfferPdbLookup ? "Querying RCSB PDB REST API..." : "Querying NCBI PubChem REST API...",
            SystemColors.GrayText);

        try
        {
            if (canOfferPdbLookup)
            {
                var pdbId = _info.Smiles.Substring(4).Trim();
                var (pdbTitle, weightKDa) = await Task.Run(() => RcsbPdbClient.ResolvePdb(pdbId));
                if (IsDisposed) return;

                if (!string.IsNullOrWhiteSpace(pdbTitle))
                {
                    _info.CompoundName = pdbTitle;
                    if (weightKDa.HasValue && weightKDa.Value > 0)
                        _info.MolecularWeight = weightKDa.Value * 1000.0;

                    UpdateRowWithCopy(_nameRowIndex, "Substance Name", pdbTitle, pdbTitle);
                    SyncPdbMolecularWeightRow();
                    btnLookupOnline.Visible = false;
                    SetStatus($"Resolved PDB {pdbId} metadata from RCSB.", UiTheme.SuccessText);
                }
                else
                {
                    btnLookupOnline.Enabled = true;
                    SetStatus($"Could not resolve metadata for PDB '{pdbId}' from RCSB.", UiTheme.WarningText);
                }
            }
            else
            {
                bool missingName = string.IsNullOrWhiteSpace(_info.SubstanceName);
                bool missingCas = string.IsNullOrWhiteSpace(_info.CasNumber);
                var resolved = await Task.Run(() => CompoundInfoResolver.AttachIdentifiers(_info, true, _documentKey));
                if (IsDisposed) return;

                bool foundName = missingName && !string.IsNullOrWhiteSpace(resolved.SubstanceName);
                bool foundCas = missingCas && !string.IsNullOrWhiteSpace(resolved.CasNumber);
                if (foundName)
                {
                    _info.CompoundName = resolved.CompoundName;
                    _info.IupacName = resolved.IupacName;
                    UpdateRowWithCopy(_nameRowIndex, "Substance Name", resolved.SubstanceName, resolved.SubstanceName);
                    if (!string.IsNullOrWhiteSpace(resolved.IupacName) &&
                        !string.Equals(resolved.IupacName, resolved.SubstanceName, StringComparison.OrdinalIgnoreCase))
                    {
                        InsertDynamicRow(_nameRowIndex + 1, "IUPAC Name", resolved.IupacName, resolved.IupacName);
                    }
                }
                else if (missingName)
                {
                    _dgv.Rows[_nameRowIndex].Cells[_colVal.Index].Value = "(Unregistered or hypothetical compound)";
                }

                if (foundCas && _casRow != null)
                {
                    _info.CasNumber = resolved.CasNumber;
                    UpdateRowWithCopy(_casRow.Index, "CAS Number", resolved.CasNumber, resolved.CasNumber);
                }

                bool complete = (!missingName || foundName) && (!missingCas || foundCas);
                btnLookupOnline.Visible = !complete;
                btnLookupOnline.Enabled = NetworkPolicyManager.CanUsePubChemForDocument(_documentKey);
                if (complete)
                    SetStatus("PubChem identifiers are available in the local cache.", UiTheme.SuccessText);
                else if (foundName || foundCas)
                    SetStatus(foundCas ? "CAS Number found. PubChem returned no name." : "Name found. PubChem returned no CAS Number.", UiTheme.WarningText);
                else
                    SetStatus("PubChem returned no matching name or CAS Number.", UiTheme.WarningText);
            }
        }
        catch
        {
            if (!IsDisposed)
            {
                btnLookupOnline.Enabled = NetworkPolicyManager.CanUsePubChemForDocument(_documentKey);
                SetStatus("Online lookup failed — check network connection and try again.", UiTheme.ErrorText);
            }
        }
    }

    private void UpdateRowWithCopy(int rowIndex, string propName, string displayValue, string payload)
    {
        var row = _dgv.Rows[rowIndex];
        row.Cells[_colVal.Index].Value = displayValue;
        row.Cells[_colAction.Index] = new DataGridViewButtonCell { Value = "Copy" };
        row.Tag = (PropertyName: propName, Payload: payload);
        row.Cells[_colVal.Index].ToolTipText = $"{propName}: {displayValue}\nDouble-click or press Ctrl+C to copy";
    }

    private void InsertDynamicRow(int insertIdx, string propName, string displayValue, string payload)
    {
        if (_copiedRowIndex >= insertIdx) _copiedRowIndex++;
        var icon = UiIcons.GetPropertyIcon(propName, _dpiScale);
        _dgv.Rows.Insert(insertIdx, icon, propName, displayValue, "Copy");
        var row = _dgv.Rows[insertIdx];
        row.Tag = (PropertyName: propName, Payload: payload);
        row.Cells[_colVal.Index].ToolTipText = $"{propName}: {displayValue}\nDouble-click or press Ctrl+C to copy";
    }

    private void SyncPdbMolecularWeightRow()
    {
        if (_info.MolecularWeight <= 0) return;

        string mwText = _info.MolecularWeight.ToString("F2", CultureInfo.InvariantCulture);
        string mwDisplay = $"{mwText} g/mol";
        for (int r = 0; r < _dgv.Rows.Count; r++)
        {
            if (_dgv.Rows[r].Tag is ValueTuple<string, string> t && t.Item1 == "Molecular Weight")
            {
                UpdateRowWithCopy(r, "Molecular Weight", mwDisplay, mwText);
                return;
            }
        }

        InsertDynamicRow(_nameRowIndex + 1, "Molecular Weight", mwDisplay, mwText);
    }

    private void ExecuteSummaryCopy(MoleculeSummaryFormat format)
    {
        _lastUsedFormat = format;
        int idx = Array.FindIndex(SummaryFormats, f => f.Format == format);
        if (idx >= 0 && _cboFormat.SelectedIndex != idx)
            _cboFormat.SelectedIndex = idx;

        string text = _info.FormatClipboardSummary(format);
        string? html = _info.FormatHtmlForSummary(format);
        bool ok = false;
        try { ok = SafeClipboard.SetTextAndHtml(text, html); } catch { }
        if (!ok)
        {
            SetStatus("Clipboard is busy — please try copying again.", UiTheme.ErrorText);
            return;
        }

        string displayName = idx >= 0 ? SummaryFormats[idx].DisplayName : "Summary";
        SetStatus($"Copied {displayName} to clipboard.", UiTheme.SuccessText);
        MoleculeNotification.NotifyCopied($"Molecule Info ({displayName})", _info.SubstanceName ?? _info.Formula ?? "All properties");
    }

    private void CopyRow(int rowIndex)
    {
        if (rowIndex < 0 || rowIndex >= _dgv.Rows.Count) return;
        if (_dgv.Rows[rowIndex].Tag is not (string propName, string payload) || string.IsNullOrEmpty(payload))
            return;

        bool ok = false;
        try { ok = SafeClipboard.SetText(payload); } catch { }
        if (!ok)
        {
            SetStatus("Clipboard is busy — please try copying again.", UiTheme.ErrorText);
            return;
        }

        if (_copiedRowIndex >= 0 && _copiedRowIndex < _dgv.Rows.Count &&
            _dgv.Rows[_copiedRowIndex].Cells[_colAction.Index] is DataGridViewButtonCell)
        {
            _dgv.Rows[_copiedRowIndex].Cells[_colAction.Index].Value = "Copy";
        }

        if (_dgv.Rows[rowIndex].Cells[_colAction.Index] is DataGridViewButtonCell)
        {
            _dgv.Rows[rowIndex].Cells[_colAction.Index].Value = "Copied";
            _copiedRowIndex = rowIndex;
            _rowResetTimer.Stop();
            _rowResetTimer.Start();
        }

        SetStatus($"Copied {propName} to clipboard.", UiTheme.SuccessText);
        MoleculeNotification.NotifyCopied($"Molecule Info ({propName})", payload);
    }

    private void CopyPreviewAsSvg()
    {
        try
        {
            var svg = MoleculeRenderer.RenderSvg(_info.Smiles, RenderOptions.Default);
            if (!string.IsNullOrEmpty(svg) && SvgClipboardHelper.CopySvgToClipboard(svg))
            {
                SetStatus("Copied 2D structure preview as Vector SVG.", UiTheme.SuccessText);
                MoleculeNotification.NotifyCopied("Vector SVG", _info.SubstanceName ?? _info.Formula ?? "Structure preview");
                return;
            }
        }
        catch { }

        SetStatus("Could not copy Vector SVG to clipboard.", UiTheme.ErrorText);
    }

    private void CopyPreviewAsPng()
    {
        try
        {
            if (MoleculeActionHelper.TryCopyPngImage(_info.Smiles))
            {
                SetStatus("Copied 2D structure preview as transparent PNG.", UiTheme.SuccessText);
                MoleculeNotification.NotifyCopied("PNG Image", _info.SubstanceName ?? _info.Formula ?? "Structure preview");
                return;
            }
        }
        catch { }

        SetStatus("Could not copy PNG image to clipboard.", UiTheme.ErrorText);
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
