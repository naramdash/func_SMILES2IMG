using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using Smiles2Img.Network;
using Smiles2Img.Office;

namespace Smiles2Img.UI;

/// <summary>
/// Tab page builders (Overview, Third-Party Components, License Notices, Network &amp; Privacy)
/// for <see cref="AboutDialog"/>.
/// </summary>
public sealed partial class AboutDialog
{
    private static void BuildOverviewTab(TabPage tab, float dpiScale, string docsUrl)
    {
        var boldFont = UiTheme.BoldUiFont;
        var metaGrid = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            Margin = Padding.Empty,
            Padding = new Padding(2, 0, 2, (int)(8 * dpiScale))
        };
        metaGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, (int)(130 * dpiScale)));
        metaGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

        void AddRow(string labelText, Control valueControl)
        {
            metaGrid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var lbl = new Label
            {
                Text = labelText,
                Font = boldFont,
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                Margin = new Padding(0, 4, 8, 4)
            };
            valueControl.Anchor = AnchorStyles.Left;
            valueControl.Margin = new Padding(0, 4, 0, 4);
            metaGrid.Controls.Add(lbl);
            metaGrid.Controls.Add(valueControl);
        }

        static LinkLabel CreateLink(string url)
        {
            var link = new LinkLabel { Text = url, AutoSize = true, Cursor = Cursors.Hand };
            link.LinkClicked += (_, _) => DialogHelper.OpenUrl(url);
            return link;
        }

        AddRow("Project:", new Label { Text = "func_SMILES2IMG", AutoSize = true, UseMnemonic = false });
        AddRow("Version:", new Label { Text = $"{GetProductVersion()} (Excel · Word · PowerPoint)", AutoSize = true, UseMnemonic = false });
        AddRow("Author:", new Label { Text = "KimJuho (naramdash)", AutoSize = true, UseMnemonic = false });
        AddRow("License:", new Label { Text = "MIT License (Free & Open Source)", AutoSize = true, UseMnemonic = false });
        AddRow("Repository:", CreateLink(ReleaseUpdateService.RepoUrl));
        AddRow("Documentation:", CreateLink(docsUrl));

        var grpCapabilities = new GroupBox
        {
            Text = "Capabilities && Offline Local Engines",
            Dock = DockStyle.Fill,
            Padding = new Padding((int)(10 * dpiScale), (int)(8 * dpiScale), (int)(10 * dpiScale), (int)(10 * dpiScale))
        };

        var rdkitVer = ThirdPartyComponentCatalog.GetRuntimeRdkitVersion();
        var (scrollHost, _) = DialogHelper.CreateScrollableWrappedLabel(
            "func_SMILES2IMG integrates chemical structure sketching, 22 strict worksheet formulas, and 3D macromolecular visualization directly inside Excel, Word, and PowerPoint.\r\n\r\n" +
            "• Microsoft Excel: In-cell (=SMILES2IMG), floating (=SMILES2IMG.FLOAT), SMILES property/complexity/search UDFs (=SMILES2MW, =SMILES2LOGP, =SMILES2TPSA, =SMILES2FSP3, =SMILES.MATCH), and Name/CAS/InChI bridges (=NAME2SMILES, =SMILES2NAME, =CAS2SMILES, =SMILES2CAS, =CAS2NAME, =NAME2CAS, =INCHI2SMILES, =INCHI2INCHIKEY).\r\n" +
            "• Microsoft Word: Inline and floating high-resolution structure images, lossless Vector SVG / CDXML / KET copy, Style Presets, and live KET metadata round-trip editing.\r\n" +
            "• Microsoft PowerPoint: Slide shapes with KET metadata, 3D Mol* (.glb / 2D) models, Style Presets, and property export.\r\n" +
            $"• Built-in Offline Engines: Native Clang RDKit {rdkitVer}, EPAM Indigo C++ Toolkit, EPAM Ketcher, Mol* 3D Viewer, and IUPAC InChI {ThirdPartyComponentCatalog.GetRuntimeInchiVersion()} running locally without external servers.");

        grpCapabilities.Controls.Add(scrollHost);

        tab.Controls.Add(grpCapabilities);
        tab.Controls.Add(metaGrid);
    }

    private static void BuildComponentsTab(TabPage tab, float dpiScale)
    {
        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2
        };
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 58f));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 42f));

        // Standard DataGridView with AutoSizeColumnsMode.Fill avoids trailing blank space
        var grid = new DataGridView
        {
            Dock = DockStyle.Fill,
            ReadOnly = true,
            AllowUserToAddRows = false,
            AllowUserToDeleteRows = false,
            AllowUserToResizeRows = false,
            AllowUserToOrderColumns = false,
            RowHeadersVisible = false,
            MultiSelect = false,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells,
            BackgroundColor = SystemColors.Window,
            ScrollBars = ScrollBars.Vertical,
            ShowCellToolTips = true
        };
        grid.DefaultCellStyle.Padding = new Padding(4, 2, 4, 2);

        grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Component", HeaderText = "Component", AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells, SortMode = DataGridViewColumnSortMode.NotSortable });
        grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Version", HeaderText = "Version", AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells, SortMode = DataGridViewColumnSortMode.NotSortable });
        grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "License", HeaderText = "License", AutoSizeMode = DataGridViewAutoSizeColumnMode.AllCells, SortMode = DataGridViewColumnSortMode.NotSortable });
        grid.Columns.Add(new DataGridViewTextBoxColumn { Name = "Website", HeaderText = "Website (Double-click row to open)", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, SortMode = DataGridViewColumnSortMode.NotSortable });

        var components = ThirdPartyComponentCatalog.BuildComponents();
        foreach (var c in components)
        {
            int idx = grid.Rows.Add(c.Name, c.Version, c.License, c.Website);
            grid.Rows[idx].Tag = c;
        }

        // Standard GroupBox details pane (no fake TextBox caret or idle vertical scrollbar)
        var grpDetail = new GroupBox
        {
            Text = "Selected Component Details",
            Dock = DockStyle.Fill,
            Padding = new Padding((int)(10 * dpiScale), (int)(8 * dpiScale), (int)(10 * dpiScale), (int)(8 * dpiScale)),
            Margin = new Padding(0, (int)(8 * dpiScale), 0, 0)
        };

        var detailLayout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3
        };
        detailLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        detailLayout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        detailLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

        var lblTitle = new Label
        {
            Font = UiTheme.BoldUiFont,
            AutoSize = true,
            UseMnemonic = false,
            Margin = new Padding(0, 0, 0, 4)
        };

        var linkWeb = new LinkLabel
        {
            AutoSize = true,
            Cursor = Cursors.Hand,
            Margin = new Padding(0, 0, 0, 6)
        };
        linkWeb.LinkClicked += (_, _) =>
        {
            if (!string.IsNullOrWhiteSpace(linkWeb.Text))
                DialogHelper.OpenUrl(linkWeb.Text);
        };

        var (detailScroll, lblDetailDesc) = DialogHelper.CreateScrollableWrappedLabel();

        detailLayout.Controls.Add(lblTitle, 0, 0);
        detailLayout.Controls.Add(linkWeb, 0, 1);
        detailLayout.Controls.Add(detailScroll, 0, 2);
        grpDetail.Controls.Add(detailLayout);

        void UpdateDetail(ThirdPartyComponentCatalog.ComponentInfo c)
        {
            lblTitle.Text = $"{c.Name} (v{c.Version}) — {c.License}";
            linkWeb.Text = c.Website;
            lblDetailDesc.Text = $"{c.Copyright}\r\n\r\n{c.Description}";
        }

        grid.SelectionChanged += (_, _) =>
        {
            if (grid.CurrentRow?.Tag is ThirdPartyComponentCatalog.ComponentInfo ci)
                UpdateDetail(ci);
        };
        grid.CellDoubleClick += (_, e) =>
        {
            if (e.RowIndex >= 0 && grid.Rows[e.RowIndex].Tag is ThirdPartyComponentCatalog.ComponentInfo ci && !string.IsNullOrEmpty(ci.Website))
                DialogHelper.OpenUrl(ci.Website);
        };

        if (grid.Rows.Count > 0)
        {
            grid.Rows[0].Selected = true;
            UpdateDetail(components[0]);
        }

        layout.Controls.Add(grid, 0, 0);
        layout.Controls.Add(grpDetail, 0, 1);
        tab.Controls.Add(layout);
    }

    private static void BuildFullNoticesTab(TabPage tab, float dpiScale, int btnH, List<Font> ownedFonts)
    {
        var topBar = new FlowLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Padding = new Padding(0, 0, 0, (int)(8 * dpiScale))
        };

        var btnCopyNotices = DialogHelper.CreateStandardButton("Copy Full License Notices", (int)(160 * dpiScale), btnH, new Padding(0, 0, (int)(10 * dpiScale), 0));
        btnCopyNotices.TabIndex = 0;
        var lblCopyStatus = new Label
        {
            Text = "",
            UseMnemonic = false,
            AutoSize = true,
            ForeColor = UiTheme.SuccessText,
            Margin = new Padding(0, (int)(6 * dpiScale), 0, 0)
        };

        var noticesFont = new Font("Consolas", 9.0f, FontStyle.Regular);
        ownedFonts.Add(noticesFont);
        var noticesText = BuildFullNoticesText();
        var txt = new TextBox
        {
            Dock = DockStyle.Fill,
            Multiline = true,
            ReadOnly = true,
            WordWrap = true,
            TabIndex = 1,
            ScrollBars = ScrollBars.Vertical,
            BackColor = SystemColors.Window,
            ForeColor = SystemColors.WindowText,
            Font = noticesFont,
            Text = noticesText
        };
        tab.Enter += (_, _) => txt.Select(0, 0);

        btnCopyNotices.Click += (_, _) =>
        {
            try
            {
                SafeClipboard.SetText(txt.Text);
                lblCopyStatus.Text = "Copied full notices to clipboard.";
            }
            catch { }
        };

        topBar.Controls.Add(btnCopyNotices);
        topBar.Controls.Add(lblCopyStatus);

        tab.Controls.Add(txt);
        tab.Controls.Add(topBar);
    }

    private void BuildNetworkPrivacyTab(TabPage tab, float dpiScale, int btnH)
    {
        var layout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 4,
            Margin = Padding.Empty
        };
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

        var lblStatusBanner = new Label
        {
            Font = UiTheme.BoldUiFont,
            AutoSize = true,
            UseMnemonic = false,
            Margin = new Padding(2, 2, 2, (int)(8 * dpiScale))
        };

        var chkOnlineMaster = new CheckBox
        {
            Name = "chkOnlineLookupMaster",
            AutoSize = true,
            UseMnemonic = false,
            Margin = new Padding(2, 0, 2, (int)(10 * dpiScale))
        };

        var grpServices = new GroupBox
        {
            Text = "Allowed External Services (per-user preferences when Online Lookup is ON)",
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Padding = new Padding((int)(12 * dpiScale), (int)(8 * dpiScale), (int)(12 * dpiScale), (int)(10 * dpiScale)),
            Margin = new Padding(0, 0, 0, (int)(10 * dpiScale))
        };

        var servicePanel = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink
        };

        var chkPubChem = new CheckBox
        {
            Name = "chkAllowPubChemLookup",
            Text = "PubChem Name/SMILES && RCSB PDB metadata lookup (sends queried names/SMILES to NCBI/RCSB)",
            AutoSize = true,
            Margin = new Padding(0, 3, 0, 3)
        };
        var chkMolstar = new CheckBox
        {
            Name = "chkAllowMolstarRemoteFetch",
            Text = "Mol* 3D Viewer remote PDB / AlphaFold structure downloads (models.rcsb.org, alphafold.ebi.ac.uk)",
            AutoSize = true,
            Margin = new Padding(0, 3, 0, 3)
        };
        var chkUpdates = new CheckBox
        {
            Name = "chkAllowUpdateCheck",
            Text = "GitHub Releases update check ([Check for Updates] button)",
            AutoSize = true,
            Margin = new Padding(0, 3, 0, 3)
        };

        servicePanel.Controls.Add(chkPubChem, 0, 0);
        servicePanel.Controls.Add(chkMolstar, 0, 1);
        servicePanel.Controls.Add(chkUpdates, 0, 2);
        grpServices.Controls.Add(servicePanel);

        var grpCache = new GroupBox
        {
            Text = "Offline Local Engines && Persistent Cache",
            Dock = DockStyle.Top,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            Padding = new Padding((int)(12 * dpiScale), (int)(8 * dpiScale), (int)(12 * dpiScale), (int)(10 * dpiScale))
        };

        var cacheLayout = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 2,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink
        };

        var lblOfflineNote = new Label
        {
            Text = $"RDKit descriptors/SMARTS, Indigo 2D rendering, EPAM Ketcher, the built-in {OfflineCompoundCatalog.Count}-compound catalog, and local Mol* .pdb/.cif files always work 100% offline. Previously resolved PubChem entries are cached locally for 30 days.",
            AutoSize = true,
            MaximumSize = new Size((int)(660 * dpiScale), 0),
            ForeColor = SystemColors.GrayText,
            Margin = new Padding(0, 0, 0, (int)(8 * dpiScale))
        };
        cacheLayout.SizeChanged += (_, _) =>
        {
            int avail = Math.Max(220, cacheLayout.ClientSize.Width - 8);
            if (lblOfflineNote.MaximumSize.Width != avail)
                lblOfflineNote.MaximumSize = new Size(avail, 0);
        };

        var cacheActionFlow = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Margin = Padding.Empty
        };

        var btnClearCache = DialogHelper.CreateStandardButton("Clear Local PubChem Cache", (int)(180 * dpiScale), btnH, new Padding(0, 0, (int)(10 * dpiScale), 0));
        btnClearCache.Name = "btnClearPubChemCache";
        var lblCacheStatus = new Label
        {
            Text = "",
            AutoSize = true,
            UseMnemonic = false,
            ForeColor = UiTheme.SuccessText,
            Margin = new Padding(0, (int)(6 * dpiScale), 0, 0)
        };
        btnClearCache.Click += (_, _) =>
        {
            try
            {
                PubChemResolver.ClearLocalDiskCache();
                lblCacheStatus.ForeColor = UiTheme.SuccessText;
                lblCacheStatus.Text = "Cleared local PubChem cache.";
            }
            catch
            {
                lblCacheStatus.ForeColor = UiTheme.ErrorText;
                lblCacheStatus.Text = "Could not clear local cache.";
            }
        };
        cacheActionFlow.Controls.Add(btnClearCache);
        cacheActionFlow.Controls.Add(lblCacheStatus);

        cacheLayout.Controls.Add(lblOfflineNote, 0, 0);
        cacheLayout.Controls.Add(cacheActionFlow, 0, 1);
        grpCache.Controls.Add(cacheLayout);

        bool syncingUi = false;
        void RefreshUiFromPolicy()
        {
            if (IsDisposed) return;
            syncingUi = true;
            try
            {
                bool locked = NetworkPolicyManager.IsPolicyLocked;
                bool online = NetworkPolicyManager.IsOnlineEnabled;
                var activeDocName = NetworkPolicyManager.ActiveDocumentName;

                chkOnlineMaster.Text = string.IsNullOrWhiteSpace(activeDocName)
                    ? "Enable Online Lookup for this file (saved in document CustomXMLParts; defaults to OFF for new files)"
                    : $"Enable Online Lookup for \"{activeDocName}\" (saved in this file's CustomXMLParts)";
                chkOnlineMaster.Checked = online;
                chkOnlineMaster.Enabled = !locked;

                chkPubChem.Checked = NetworkPolicyManager.AllowPubChemLookup;
                chkMolstar.Checked = NetworkPolicyManager.AllowMolstarRemoteFetch;
                chkUpdates.Checked = NetworkPolicyManager.AllowUpdateCheck;

                bool subEnabled = !locked && online;
                chkPubChem.Enabled = subEnabled;
                chkMolstar.Enabled = subEnabled;
                chkUpdates.Enabled = subEnabled;

                if (locked)
                {
                    lblStatusBanner.ForeColor = UiTheme.WarningText;
                    lblStatusBanner.Text = $"Locked Offline by {NetworkPolicyManager.PolicyLockReason}";
                }
                else if (online)
                {
                    lblStatusBanner.ForeColor = UiTheme.SuccessText;
                    var docScope = string.IsNullOrWhiteSpace(activeDocName) ? "This File" : activeDocName;
                    lblStatusBanner.Text = $"Online Lookup: ON ({docScope}) — External requests permitted for enabled services below.";
                }
                else
                {
                    lblStatusBanner.ForeColor = UiTheme.WarningText;
                    var docScope = string.IsNullOrWhiteSpace(activeDocName) ? "This File" : activeDocName;
                    lblStatusBanner.Text = $"Online Lookup: OFF ({docScope}, Offline Mode) — All external network requests are blocked.";
                }
            }
            finally
            {
                syncingUi = false;
            }
        }

        chkOnlineMaster.CheckedChanged += (_, _) =>
        {
            if (syncingUi) return;
            NetworkPolicyManager.SetOnlineLookupEnabled(chkOnlineMaster.Checked);
            RefreshUiFromPolicy();
        };
        chkPubChem.CheckedChanged += (_, _) =>
        {
            if (syncingUi) return;
            NetworkPolicyManager.SetGranularPreferences(allowPubChem: chkPubChem.Checked);
            RefreshUiFromPolicy();
        };
        chkMolstar.CheckedChanged += (_, _) =>
        {
            if (syncingUi) return;
            NetworkPolicyManager.SetGranularPreferences(allowMolstarRemoteFetch: chkMolstar.Checked);
            RefreshUiFromPolicy();
        };
        chkUpdates.CheckedChanged += (_, _) =>
        {
            if (syncingUi) return;
            NetworkPolicyManager.SetGranularPreferences(allowUpdateCheck: chkUpdates.Checked);
            RefreshUiFromPolicy();
        };

        // Keep the dialog synchronized if settings.json changes in another Office host while open.
        _policyChangedHandler = (_, _) =>
        {
            if (IsDisposed || !IsHandleCreated) return;
            try
            {
                if (InvokeRequired) BeginInvoke((Action)RefreshUiFromPolicy);
                else RefreshUiFromPolicy();
            }
            catch { }
        };
        NetworkPolicyManager.PolicyChanged += _policyChangedHandler;

        RefreshUiFromPolicy();

        layout.Controls.Add(lblStatusBanner, 0, 0);
        layout.Controls.Add(chkOnlineMaster, 0, 1);
        layout.Controls.Add(grpServices, 0, 2);
        layout.Controls.Add(grpCache, 0, 3);
        tab.Controls.Add(layout);
    }
}
