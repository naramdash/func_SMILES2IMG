using System;
using System.Collections.Generic;
using System.Drawing;
using System.Threading;
using System.Windows.Forms;
using Smiles2Img.Rendering;

namespace Smiles2Img.UI;

/// <summary>
/// Shared DPI-aware native WinForms Style Editor dialog across Excel, Word, and PowerPoint.
/// Provides real-time Indigo 1.49.0 PNG preview on a dedicated single worker thread (80 ms debounce),
/// direct interactive click/drag/double-click substructure highlighting on the Live Preview canvas,
/// curated functional-group &amp; scaffold pickers, and two-way synchronization with v2.1 key=value style strings.
/// </summary>
public sealed partial class StyleEditorDialog : Form
{
    private readonly StyleEditorRequest _request;
    private readonly string _previewStructure;
    private readonly string _initialHighlightText;
    private readonly List<Font> _ownedFonts = new();
    private readonly ToolTip _toolTip = new();
    private readonly ContextMenuStrip _motifsMenu;
    private readonly ContextMenuStrip _scaffoldsMenu;

    private RenderOptions _currentOptions = new();
    private InteractivePreviewMap? _previewMap;
    private HashSet<int> _interactiveSelectedAtoms = new();
    private HashSet<int>? _preSingleClickSelection;
    private int _lastSingleClickAtom = -1;
    private int _lastSingleClickTickMs;
    private HighlightPickMode _highlightPickMode = HighlightPickMode.ExactAtoms;
    private bool _selectionFromCanvas;
    private bool _preserveInteractiveSelectionOnNextRender;
    private bool _suppressEvents;
    private bool _userPickedBackdrop;
    private bool _hasValidPreview;

    // Preset toggle buttons (native OS Appearance.Button RadioButtons)
    private readonly Dictionary<StylePresetId, RadioButton> _presetButtons = new();

    // Tab 1 controls (Presets, Appearance, Labels, Substructure Highlight)
    private ComboBox _cmbTheme = null!;
    private ColorSwatchButton _btnBgPick = null!;
    private CheckBox _chkBgTrans = null!;
    private TrackBar _trkWeight = null!;
    private Label _lblWeightVal = null!;
    private ComboBox _cmbCarbon = null!;
    private CheckBox _chkStereo = null!;
    private CheckBox _chkAtomNum = null!;
    private CheckBox _chkHydrogens = null!;
    private CheckBox _chkAbs = null!;
    private RadioButton _rbModeExact = null!;
    private RadioButton _rbModeSmarts = null!;
    private HintTextBox _txtHighlight = null!;
    private Button _btnClearHighlight = null!;
    private Button _btnMotifs = null!;
    private ColorSwatchButton _btnHlColorPick = null!;
    private Button _btnHlColorReset = null!;

    // Tab 2 controls (Custom Ink, Geometry, Scaffold Alignment)
    private ColorSwatchButton _btnInkPick = null!;
    private Button _btnInkReset = null!;
    private TrackBar _trkSpacing = null!;
    private Label _lblSpacingVal = null!;
    private TrackBar _trkSize = null!;
    private Label _lblSizeVal = null!;
    private TrackBar _trkMargin = null!;
    private Label _lblMarginVal = null!;
    private TrackBar _trkRot = null!;
    private Label _lblRotVal = null!;
    private TextBox _txtAlign = null!;
    private Button _btnClearAlign = null!;
    private Button _btnScaffolds = null!;
    private Button _btnUseHighlightForAlign = null!;

    // Right pane controls (Live Preview, Style String, Apply Scope)
    private PreviewCanvasPanel _previewCanvas = null!;
    private Label _lblPreviewHint = null!;
    private RadioButton _btnCanvasChecker = null!;
    private RadioButton _btnCanvasWhite = null!;
    private RadioButton _btnCanvasDark = null!;
    private Label _lblMeta = null!;
    private TextBox _txtStyle = null!;
    private RadioButton _rbScopeSelected = null!;
    private RadioButton _rbScopeAll = null!;
    private CheckBox _chkPreservePerItem = null!;
    private Button _btnApply = null!;

    // Single dedicated background preview worker + 80ms debounce
    private readonly object _renderLock = new();
    private readonly AutoResetEvent _renderSignal = new(false);
    private readonly Thread _renderThread;
    private readonly System.Windows.Forms.Timer _debounceTimer;
    private volatile bool _disposing;
    private long _renderRequestSeq;
    private long _completedRenderSeq;
    private (long Seq, string Style, string Highlight)? _pendingJob;

    public StyleEditorResult? Result { get; private set; }
    public string CurrentStyleText => _txtStyle.Text.Trim();
    public string CurrentHighlightText => _txtHighlight.Text.Trim();
    public HighlightPickMode CurrentHighlightMode => _highlightPickMode;
    public string CurrentAlignText => _txtAlign.Text.Trim();
    public InteractivePreviewMap? CurrentPreviewMap => _previewMap;
    public bool HasValidPreview => _hasValidPreview;
    public bool IsApplyEnabled => _btnApply.Enabled;
    public long CompletedRenderSeq => Interlocked.Read(ref _completedRenderSeq);

    public StyleEditorDialog(StyleEditorRequest request)
    {
        _request = request ?? new StyleEditorRequest();
        _initialHighlightText = (_request.InitialHighlight ?? "").Trim();
        _previewStructure = !string.IsNullOrWhiteSpace(_request.PreviewStructure)
            ? _request.PreviewStructure!.Trim()
            : DefaultPreviewSampleSmiles;

        float dpi = DialogHelper.ConfigureStandardForm(
            this,
            "func_SMILES2IMG — Style Editor",
            UiIcons.MoleculeInfoIcon,
            baseWidth: 900,
            baseHeight: 620,
            minWidth: 780,
            minHeight: 540);

        int pad = (int)(12 * dpi);
        var monoFont = new Font("Consolas", Math.Max(9f, Font.Size), FontStyle.Regular);
        var smallFont = new Font(Font.FontFamily, Math.Max(8f, Font.Size - 0.7f), FontStyle.Regular);
        _ownedFonts.Add(monoFont);
        _ownedFonts.Add(smallFont);

        _motifsMenu = BuildQueryPresetMenu(HighlightMotifs, AppendHighlightMotif);
        _scaffoldsMenu = BuildQueryPresetMenu(AlignmentScaffolds, ApplyAlignmentScaffold);

        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 2,
            RowCount = 2,
            Padding = new Padding(pad)
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 48f));
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 52f));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        var tabs = new TabControl
        {
            Dock = DockStyle.Fill,
            Margin = new Padding(0, 0, pad, 0)
        };
        tabs.TabPages.Add(BuildBasicTab(dpi, monoFont, smallFont));
        tabs.TabPages.Add(BuildAdvancedTab(dpi, monoFont, smallFont));
        root.Controls.Add(tabs, 0, 0);

        root.Controls.Add(BuildRightPane(dpi, monoFont, smallFont), 1, 0);

        var (bottomBar, btnCancel) = BuildBottomBar(dpi);
        root.Controls.Add(bottomBar, 0, 1);
        root.SetColumnSpan(bottomBar, 2);
        Controls.Add(root);

        AcceptButton = _btnApply;
        CancelButton = btnCancel;

        // Initialize debounce timer + dedicated single background worker thread
        _debounceTimer = new System.Windows.Forms.Timer { Interval = 80 };
        _debounceTimer.Tick += (_, _) =>
        {
            _debounceTimer.Stop();
            EnqueuePreviewRender();
        };

        _renderThread = new Thread(PreviewWorkerLoop)
        {
            IsBackground = true,
            Name = "StyleEditorPreviewWorker"
        };
        _renderThread.Start();

        InitializeStateFromRequest();
        EnqueuePreviewRender();
    }

    private void InitializeStateFromRequest()
    {
        if (!_request.HasSelection || _request.DefaultApplyToAll)
            _rbScopeAll.Checked = true;
        else
            _rbScopeSelected.Checked = true;
        UpdatePreserveCheckboxState();

        _suppressEvents = true;
        _txtHighlight.Text = (_request.InitialHighlight ?? "").Trim();
        var initialMode = ResolveInitialHighlightMode(_txtHighlight.Text);
        SetHighlightPickMode(initialMode, convertCurrentSelection: false);
        if (RenderOptions.TryParse(_request.InitialStyle, _request.InitialHighlight, out var initialOpts, out _))
        {
            _currentOptions = initialOpts;
            _txtStyle.Text = initialOpts.ToMinimalStyleString();
        }
        else
        {
            _currentOptions = new RenderOptions();
            _txtStyle.Text = (_request.InitialStyle ?? "").Trim();
        }
        SyncControlsFromOptions();
        UpdateQueryActionButtons();
        UpdatePreviewHintText();
        AutoSelectBackdropForOptions();
        _suppressEvents = false;
    }

    private TabPage BuildBasicTab(float dpi, Font monoFont, Font smallFont)
    {
        var tabBasic = new TabPage("Presets & Labels") { Padding = new Padding((int)(8 * dpi)), BackColor = SystemColors.Window };

        var basicPanel = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 4,
            AutoScroll = true
        };
        basicPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        basicPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        basicPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        basicPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

        // 1A. Quick Presets
        var grpPresets = new GroupBox
        {
            Text = "Quick Presets",
            Dock = DockStyle.Top,
            AutoSize = true,
            Padding = new Padding((int)(8 * dpi), (int)(5 * dpi), (int)(8 * dpi), (int)(6 * dpi)),
            Margin = new Padding(0, 0, 0, (int)(6 * dpi))
        };
        var presetGrid = new TableLayoutPanel
        {
            Dock = DockStyle.Top,
            AutoSize = true,
            ColumnCount = 3,
            RowCount = 3
        };
        for (int c = 0; c < 3; c++) presetGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f / 3f));

        var presetLayout = new (StylePresetId Id, string Label, string Tip, int Row, int Col)[]
        {
            (StylePresetId.Default,  "Standard",      "Default IUPAC CPK color on transparent background (weight 1.5)", 0, 0),
            (StylePresetId.Acs,      "ACS 1996",      "ACS Document 1996 pure B&W (thin 1.0, 18% spacing) for journal submissions", 0, 1),
            (StylePresetId.AcsColor, "ACS Color",     "ACS Document 1996 thin geometry (1.0) with CPK heteroatom colors for theses, TOCs & color journals", 0, 2),
            (StylePresetId.Patent,   "Patent",        "USPTO/EPO/KIPO bold B&W (1.8 thickness, 20% spacing, terminal CH3)", 1, 0),
            (StylePresetId.Textbook, "Textbook",      "Classroom & general chemistry CPK color with all carbons/CH3/CH2 shown (carbon=all)", 1, 1),
            (StylePresetId.Expanded, "Exam / Full H", "High-school exam & general chemistry expanded B&W (1.4 thickness, all C & explicit -H bonds)", 1, 2),
            (StylePresetId.Slide,    "Slide Bold",    "Bold CPK color (2.0) for bright slides & posters", 2, 0),
            (StylePresetId.Dark,     "Dark Pastel",   "High-contrast pastel CPK + white carbon bonds for dark slides", 2, 1),
            (StylePresetId.DarkMono, "Dark White",    "Pure white monochrome + bold bonds for projectors & chalkboards", 2, 2)
        };
        foreach (var def in presetLayout)
        {
            var btn = new RadioButton
            {
                Appearance = Appearance.Button,
                AutoCheck = false,
                UseVisualStyleBackColor = true,
                Text = def.Label,
                TextAlign = ContentAlignment.MiddleCenter,
                Font = Font,
                Dock = DockStyle.Fill,
                Height = Math.Max(27, (int)(27 * dpi)),
                Margin = new Padding(2),
                Tag = def.Id
            };
            btn.Click += (_, _) => ApplyPresetFromUi(def.Id);
            _toolTip.SetToolTip(btn, def.Tip);
            _presetButtons[def.Id] = btn;
            presetGrid.Controls.Add(btn, def.Col, def.Row);
        }
        grpPresets.Controls.Add(presetGrid);
        basicPanel.Controls.Add(grpPresets, 0, 0);

        // 1B. Theme, Background & Weight
        var grpAppearance = new GroupBox
        {
            Text = "Theme, Background && Weight",
            Dock = DockStyle.Top,
            AutoSize = true,
            Padding = new Padding((int)(8 * dpi), (int)(5 * dpi), (int)(8 * dpi), (int)(6 * dpi)),
            Margin = new Padding(0, 0, 0, (int)(6 * dpi))
        };
        var appGrid = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 3, RowCount = 3 };
        appGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, (int)(86 * dpi)));
        appGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        appGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, (int)(100 * dpi)));

        appGrid.Controls.Add(MakeFieldLabel("Theme:", Font), 0, 0);
        _cmbTheme = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill, Font = Font };
        _cmbTheme.Items.AddRange(["Color (CPK)", "B&W Monochrome", "Dark (Pastel CPK)", "Dark (Pure White)"]);
        _cmbTheme.SelectedIndexChanged += (_, _) => OnThemeChanged();
        appGrid.Controls.Add(_cmbTheme, 1, 0);
        appGrid.SetColumnSpan(_cmbTheme, 2);

        appGrid.Controls.Add(MakeFieldLabel("Background:", Font), 0, 1);
        _chkBgTrans = new CheckBox { Text = "Transparent", AutoSize = true, Font = Font, Anchor = AnchorStyles.Left };
        _chkBgTrans.CheckedChanged += (_, _) =>
        {
            if (_suppressEvents) return;
            if (_chkBgTrans.Checked)
                _currentOptions.Background = "transparent";
            else if (string.IsNullOrWhiteSpace(_currentOptions.Background) || _currentOptions.Background == "transparent")
                _currentOptions.Background = "white";
            SyncColorSwatches();
            CommitFromControls();
        };
        _btnBgPick = MakeSwatchButton("Transparent", Font, dpi);
        _btnBgPick.Margin = new Padding(0, 2, 6, 2);
        _toolTip.SetToolTip(_btnBgPick, "Pick a solid background color (automatically unchecks Transparent).");
        _btnBgPick.Click += (_, _) => PickColorFor(
            _currentOptions.Background,
            fallback: Color.White,
            onPicked: hex =>
            {
                _suppressEvents = true;
                _chkBgTrans.Checked = false;
                _suppressEvents = false;
                _currentOptions.Background = hex;
                SyncColorSwatches();
                CommitFromControls();
            });
        appGrid.Controls.Add(_btnBgPick, 1, 1);
        appGrid.Controls.Add(_chkBgTrans, 2, 1);

        appGrid.Controls.Add(MakeFieldLabel("Weight:", Font), 0, 2);
        _trkWeight = new TrackBar { Minimum = 5, Maximum = 30, TickFrequency = 5, SmallChange = 1, LargeChange = 5, Dock = DockStyle.Fill, AutoSize = false, Height = (int)(26 * dpi) };
        _trkWeight.Scroll += (_, _) => OnWeightChanged();
        _lblWeightVal = MakeFieldLabel("1.5", smallFont, ContentAlignment.MiddleRight);
        appGrid.Controls.Add(_trkWeight, 1, 2);
        appGrid.Controls.Add(_lblWeightVal, 2, 2);

        grpAppearance.Controls.Add(appGrid);
        basicPanel.Controls.Add(grpAppearance, 0, 1);

        // 1C. Chemical Labels & Stereochemistry
        var grpLabels = new GroupBox
        {
            Text = "Chemical Labels && Stereochemistry",
            Dock = DockStyle.Top,
            AutoSize = true,
            Padding = new Padding((int)(8 * dpi), (int)(5 * dpi), (int)(8 * dpi), (int)(6 * dpi)),
            Margin = new Padding(0, 0, 0, (int)(6 * dpi))
        };
        var lblGrid = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 2, RowCount = 3 };
        lblGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));
        lblGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));

        var carbonRow = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, Margin = new Padding(0, 0, 0, 3) };
        carbonRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, (int)(68 * dpi)));
        carbonRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        carbonRow.Controls.Add(MakeFieldLabel("Carbons:", Font), 0, 0);
        _cmbCarbon = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill, Font = Font };
        _cmbCarbon.Items.AddRange(["Auto (Skeletal)", "Skeletal (Force)", "Terminal CH3", "All Carbons"]);
        _cmbCarbon.SelectedIndexChanged += (_, _) => OnCarbonChanged();
        carbonRow.Controls.Add(_cmbCarbon, 1, 0);
        lblGrid.Controls.Add(carbonRow, 0, 0);
        lblGrid.SetColumnSpan(carbonRow, 2);

        _chkStereo = new CheckBox { Text = "Stereo CIP (R/S, E/Z)", AutoSize = true, Font = Font, Margin = new Padding(2, 3, 2, 2) };
        _chkAtomNum = new CheckBox { Text = "Atom Numbers (NMR)", AutoSize = true, Font = Font, Margin = new Padding(2, 3, 2, 2) };
        _chkHydrogens = new CheckBox { Text = "Explicit Hydrogens (H)", AutoSize = true, Font = Font, Margin = new Padding(2, 3, 2, 2) };
        _chkAbs = new CheckBox { Text = "Enhanced Stereo (abs)", AutoSize = true, Font = Font, Margin = new Padding(2, 3, 2, 2) };
        _chkStereo.CheckedChanged += (_, _) => OnLabelsChanged();
        _chkAtomNum.CheckedChanged += (_, _) => OnLabelsChanged();
        _chkHydrogens.CheckedChanged += (_, _) => OnLabelsChanged();
        _chkAbs.CheckedChanged += (_, _) => OnLabelsChanged();

        lblGrid.Controls.Add(_chkStereo, 0, 1);
        lblGrid.Controls.Add(_chkAtomNum, 1, 1);
        lblGrid.Controls.Add(_chkHydrogens, 0, 2);
        lblGrid.Controls.Add(_chkAbs, 1, 2);

        grpLabels.Controls.Add(lblGrid);
        basicPanel.Controls.Add(grpLabels, 0, 2);

        // 1D. Structure Highlight (Exact Atoms @indices & Substructure SMARTS Dual Mode)
        var grpHighlight = new GroupBox
        {
            Text = "Structure Highlight",
            Dock = DockStyle.Top,
            AutoSize = true,
            Padding = new Padding((int)(8 * dpi), (int)(5 * dpi), (int)(8 * dpi), (int)(6 * dpi))
        };
        var hlGrid = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 1, RowCount = 3 };
        hlGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

        var hlModeRow = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 3, Margin = new Padding(0, 0, 0, 4) };
        hlModeRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, (int)(54 * dpi)));
        hlModeRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));
        hlModeRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50f));
        hlModeRow.Controls.Add(MakeFieldLabel("Pick:", smallFont), 0, 0);

        _rbModeExact = new RadioButton
        {
            Appearance = Appearance.Button,
            AutoCheck = false,
            UseVisualStyleBackColor = true,
            Text = "Exact Atoms (@)",
            TextAlign = ContentAlignment.MiddleCenter,
            Font = smallFont,
            Dock = DockStyle.Fill,
            Height = Math.Max(24, (int)(24 * dpi)),
            Margin = new Padding(0, 0, 2, 0)
        };
        _toolTip.SetToolTip(_rbModeExact, "Highlight ONLY the exact atoms & bonds you click or drag (e.g., @5-10, matching label=num). Never matches other spots.");
        _rbModeExact.Click += (_, _) => SetHighlightPickMode(HighlightPickMode.ExactAtoms, convertCurrentSelection: true);

        _rbModeSmarts = new RadioButton
        {
            Appearance = Appearance.Button,
            AutoCheck = false,
            UseVisualStyleBackColor = true,
            Text = "Pattern (SMARTS)",
            TextAlign = ContentAlignment.MiddleCenter,
            Font = smallFont,
            Dock = DockStyle.Fill,
            Height = Math.Max(24, (int)(24 * dpi)),
            Margin = new Padding(2, 0, 0, 0)
        };
        _toolTip.SetToolTip(_rbModeSmarts, "Extract a chemical SMILES/SMARTS substructure pattern matching all identical groups across this molecule or an entire sheet.");
        _rbModeSmarts.Click += (_, _) => SetHighlightPickMode(HighlightPickMode.SubstructureSmarts, convertCurrentSelection: true);

        hlModeRow.Controls.Add(_rbModeExact, 1, 0);
        hlModeRow.Controls.Add(_rbModeSmarts, 2, 0);

        var hlInputRow = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 2, Margin = new Padding(0, 0, 0, 4) };
        hlInputRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        hlInputRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, (int)(54 * dpi)));
        _txtHighlight = new HintTextBox { Dock = DockStyle.Fill, Font = monoFont, Placeholder = "Click/drag preview (@1-6) or SMARTS" };
        _toolTip.SetToolTip(_txtHighlight, "Click/drag on Live Preview, pick Motifs, or enter space-separated @atom indices (e.g., @1-6,12) and/or SMARTS queries.");
        _txtHighlight.TextChanged += (_, _) =>
        {
            if (!_selectionFromCanvas)
            {
                _preserveInteractiveSelectionOnNextRender = false;
                if (string.IsNullOrWhiteSpace(_txtHighlight.Text))
                    _interactiveSelectedAtoms.Clear();
            }
            UpdateQueryActionButtons();
            UpdatePreviewHintText();
            if (!_suppressEvents) SchedulePreviewRender();
        };
        _btnClearHighlight = MakeStandardButton("Clear", smallFont, (int)(24 * dpi));
        _btnClearHighlight.Margin = new Padding(4, 0, 0, 0);
        _btnClearHighlight.Click += (_, _) =>
        {
            _interactiveSelectedAtoms.Clear();
            _preSingleClickSelection = null;
            _lastSingleClickAtom = -1;
            _previewCanvas.SetPendingSelection(null);
            _txtHighlight.Text = "";
        };
        hlInputRow.Controls.Add(_txtHighlight, 0, 0);
        hlInputRow.Controls.Add(_btnClearHighlight, 1, 0);

        var hlToolRow = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 3, Margin = Padding.Empty };
        hlToolRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, (int)(88 * dpi)));
        hlToolRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        hlToolRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, (int)(54 * dpi)));

        _btnMotifs = MakeStandardButton("Motifs ▾", smallFont, (int)(26 * dpi));
        _btnMotifs.Margin = new Padding(0, 0, 6, 0);
        _toolTip.SetToolTip(_btnMotifs, "Insert common functional groups & ring systems (Benzene, -COOH, Amide, Halogens, etc.).");
        _btnMotifs.Click += (_, _) => _motifsMenu.Show(_btnMotifs, new Point(0, _btnMotifs.Height));

        _btnHlColorPick = MakeSwatchButton("Default Red", Font, dpi);
        _btnHlColorPick.Margin = new Padding(0, 0, 4, 0);
        _toolTip.SetToolTip(_btnHlColorPick, "Pick highlight ink color (hl-color=).");
        _btnHlColorPick.Click += (_, _) => PickColorFor(
            _currentOptions.HighlightColor,
            fallback: Color.FromArgb(235, 46, 46),
            onPicked: hex => { _currentOptions.HighlightColor = hex; SyncColorSwatches(); CommitFromControls(); });

        _btnHlColorReset = MakeStandardButton("Reset", smallFont, (int)(26 * dpi));
        _btnHlColorReset.Margin = Padding.Empty;
        _toolTip.SetToolTip(_btnHlColorReset, "Reset highlight color back to Default Red.");
        _btnHlColorReset.Click += (_, _) =>
        {
            _currentOptions.HighlightColor = null;
            SyncColorSwatches();
            CommitFromControls();
        };

        hlToolRow.Controls.Add(_btnMotifs, 0, 0);
        hlToolRow.Controls.Add(_btnHlColorPick, 1, 0);
        hlToolRow.Controls.Add(_btnHlColorReset, 2, 0);

        hlGrid.Controls.Add(hlModeRow, 0, 0);
        hlGrid.Controls.Add(hlInputRow, 0, 1);
        hlGrid.Controls.Add(hlToolRow, 0, 2);
        grpHighlight.Controls.Add(hlGrid);
        basicPanel.Controls.Add(grpHighlight, 0, 3);
        tabBasic.Controls.Add(basicPanel);
        return tabBasic;
    }

    private TabPage BuildAdvancedTab(float dpi, Font monoFont, Font smallFont)
    {
        var tabAdvanced = new TabPage("Geometry & Colors") { Padding = new Padding((int)(8 * dpi)), BackColor = SystemColors.Window };

        var advPanel = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 3,
            AutoScroll = true
        };
        advPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        advPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        advPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));

        // 2A. Custom Ink Color
        var grpColors = new GroupBox
        {
            Text = "Custom Ink Color",
            Dock = DockStyle.Top,
            AutoSize = true,
            Padding = new Padding((int)(8 * dpi), (int)(5 * dpi), (int)(8 * dpi), (int)(6 * dpi)),
            Margin = new Padding(0, 0, 0, (int)(8 * dpi))
        };
        var colGrid = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 3, RowCount = 1 };
        colGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, (int)(86 * dpi)));
        colGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        colGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, (int)(60 * dpi)));

        colGrid.Controls.Add(MakeFieldLabel("Ink Color:", Font), 0, 0);
        _btnInkPick = MakeSwatchButton("Auto (Theme)", Font, dpi);
        _btnInkPick.Margin = new Padding(0, 0, 4, 0);
        _toolTip.SetToolTip(_btnInkPick, "Override carbon/bond base ink color (ink=).");
        _btnInkPick.Click += (_, _) => PickColorFor(
            _currentOptions.BaseColor,
            fallback: Color.Black,
            onPicked: hex => { _currentOptions.BaseColor = hex; SyncColorSwatches(); CommitFromControls(); });
        _btnInkReset = MakeStandardButton("Reset", smallFont, (int)(26 * dpi));
        _toolTip.SetToolTip(_btnInkReset, "Reset ink color back to the active theme default.");
        _btnInkReset.Click += (_, _) =>
        {
            _currentOptions.BaseColor = _currentOptions.Theme is ColorTheme.Dark or ColorTheme.DarkMono ? "white" : null;
            SyncColorSwatches();
            CommitFromControls();
        };
        colGrid.Controls.Add(_btnInkPick, 1, 0);
        colGrid.Controls.Add(_btnInkReset, 2, 0);

        grpColors.Controls.Add(colGrid);
        advPanel.Controls.Add(grpColors, 0, 0);

        // 2B. Geometry, Scale & Rotation
        var grpGeom = new GroupBox
        {
            Text = "Geometry, Scale && Rotation",
            Dock = DockStyle.Top,
            AutoSize = true,
            Padding = new Padding((int)(8 * dpi), (int)(5 * dpi), (int)(8 * dpi), (int)(6 * dpi)),
            Margin = new Padding(0, 0, 0, (int)(8 * dpi))
        };
        var geomGrid = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 3, RowCount = 6 };
        geomGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, (int)(86 * dpi)));
        geomGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        geomGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, (int)(60 * dpi)));

        geomGrid.Controls.Add(MakeFieldLabel("Spacing (%):", Font), 0, 0);
        _trkSpacing = new TrackBar { Minimum = 10, Maximum = 35, TickFrequency = 5, Dock = DockStyle.Fill, AutoSize = false, Height = (int)(26 * dpi) };
        _trkSpacing.Scroll += (_, _) => OnSpacingChanged();
        _lblSpacingVal = MakeFieldLabel("18%", smallFont, ContentAlignment.MiddleRight);
        geomGrid.Controls.Add(_trkSpacing, 1, 0);
        geomGrid.Controls.Add(_lblSpacingVal, 2, 0);

        geomGrid.Controls.Add(MakeFieldLabel("Bond Size:", Font), 0, 1);
        _trkSize = new TrackBar { Minimum = 30, Maximum = 200, TickFrequency = 20, SmallChange = 4, LargeChange = 20, Dock = DockStyle.Fill, AutoSize = false, Height = (int)(26 * dpi) };
        _trkSize.Scroll += (_, _) => OnSizeChanged();
        _lblSizeVal = MakeFieldLabel("80 px", smallFont, ContentAlignment.MiddleRight);
        geomGrid.Controls.Add(_trkSize, 1, 1);
        geomGrid.Controls.Add(_lblSizeVal, 2, 1);

        var sizeQuick = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 3, RowCount = 1, Margin = new Padding(0, 0, 0, 4) };
        sizeQuick.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 37f));
        sizeQuick.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 35f));
        sizeQuick.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 28f));
        var sizePresets = new[] { ("Compact 48", 48), ("Normal 80", 80), ("HD 120", 120) };
        for (int i = 0; i < sizePresets.Length; i++)
        {
            var (lbl, px) = sizePresets[i];
            var b = MakeStandardButton(lbl, smallFont, (int)(24 * dpi));
            b.Margin = new Padding(i == 0 ? 0 : 2, 0, i == 2 ? 0 : 2, 0);
            b.Click += (_, _) => { _trkSize.Value = px; OnSizeChanged(); };
            sizeQuick.Controls.Add(b, i, 0);
        }
        geomGrid.Controls.Add(sizeQuick, 1, 2);
        geomGrid.SetColumnSpan(sizeQuick, 2);

        geomGrid.Controls.Add(MakeFieldLabel("Margin (px):", Font), 0, 3);
        _trkMargin = new TrackBar { Minimum = 0, Maximum = 80, TickFrequency = 10, SmallChange = 2, LargeChange = 10, Dock = DockStyle.Fill, AutoSize = false, Height = (int)(26 * dpi) };
        _trkMargin.Scroll += (_, _) => OnMarginChanged();
        _lblMarginVal = MakeFieldLabel("30 px", smallFont, ContentAlignment.MiddleRight);
        geomGrid.Controls.Add(_trkMargin, 1, 3);
        geomGrid.Controls.Add(_lblMarginVal, 2, 3);

        geomGrid.Controls.Add(MakeFieldLabel("Rotate (°):", Font), 0, 4);
        _trkRot = new TrackBar { Minimum = -180, Maximum = 180, TickFrequency = 45, SmallChange = 5, LargeChange = 45, Dock = DockStyle.Fill, AutoSize = false, Height = (int)(26 * dpi) };
        _trkRot.Scroll += (_, _) => OnRotationChanged();
        _lblRotVal = MakeFieldLabel("0°", smallFont, ContentAlignment.MiddleRight);
        geomGrid.Controls.Add(_trkRot, 1, 4);
        geomGrid.Controls.Add(_lblRotVal, 2, 4);

        var rotQuick = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 4, RowCount = 1, Margin = new Padding(0, 0, 0, 2) };
        for (int c = 0; c < 4; c++) rotQuick.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25f));
        var rotPresets = new[] { -90, 0, 90, 180 };
        for (int i = 0; i < rotPresets.Length; i++)
        {
            var deg = rotPresets[i];
            var b = MakeStandardButton($"{deg}°", smallFont, (int)(24 * dpi));
            b.Margin = new Padding(i == 0 ? 0 : 2, 0, i == 3 ? 0 : 2, 0);
            b.Click += (_, _) => { _trkRot.Value = deg; OnRotationChanged(); };
            rotQuick.Controls.Add(b, i, 0);
        }
        geomGrid.Controls.Add(rotQuick, 1, 5);
        geomGrid.SetColumnSpan(rotQuick, 2);

        grpGeom.Controls.Add(geomGrid);
        advPanel.Controls.Add(grpGeom, 0, 1);

        // 2C. Scaffold Alignment
        var grpAlign = new GroupBox
        {
            Text = "Scaffold Alignment (Template SMILES)",
            Dock = DockStyle.Top,
            AutoSize = true,
            Padding = new Padding((int)(8 * dpi), (int)(5 * dpi), (int)(8 * dpi), (int)(6 * dpi))
        };
        var alignGrid = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 1, RowCount = 2 };
        alignGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

        var alignInputRow = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 2, Margin = new Padding(0, 0, 0, 4) };
        alignInputRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        alignInputRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, (int)(56 * dpi)));
        _txtAlign = new HintTextBox { Dock = DockStyle.Fill, Font = monoFont, Placeholder = "e.g., c1ccccc1 (or pick Scaffolds)" };
        _txtAlign.TextChanged += (_, _) =>
        {
            UpdateQueryActionButtons();
            OnAlignChanged();
        };
        _toolTip.SetToolTip(_txtAlign, "Optional SMILES/SMARTS scaffold (>=2 atoms) to align 2D orientation across a series (align=).");
        _btnClearAlign = MakeStandardButton("Clear", smallFont, (int)(24 * dpi));
        _btnClearAlign.Margin = new Padding(4, 0, 0, 0);
        _btnClearAlign.Click += (_, _) => { _txtAlign.Text = ""; };
        alignInputRow.Controls.Add(_txtAlign, 0, 0);
        alignInputRow.Controls.Add(_btnClearAlign, 1, 0);

        var alignToolRow = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 3, Margin = Padding.Empty };
        alignToolRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, (int)(96 * dpi)));
        alignToolRow.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, (int)(108 * dpi)));
        alignToolRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

        _btnScaffolds = MakeStandardButton("Scaffolds ▾", smallFont, (int)(26 * dpi));
        _btnScaffolds.Margin = new Padding(0, 0, 6, 0);
        _toolTip.SetToolTip(_btnScaffolds, "Pick a common ring core scaffold (Benzene, Indole, Pyridine, Purine, etc.).");
        _btnScaffolds.Click += (_, _) => _scaffoldsMenu.Show(_btnScaffolds, new Point(0, _btnScaffolds.Height));

        _btnUseHighlightForAlign = MakeStandardButton("Use Highlight", smallFont, (int)(26 * dpi));
        _btnUseHighlightForAlign.Margin = Padding.Empty;
        _toolTip.SetToolTip(_btnUseHighlightForAlign, "Copy the current single-fragment Substructure Highlight into Scaffold Alignment (select a ring on Live Preview first!).");
        _btnUseHighlightForAlign.Click += (_, _) => UseHighlightAsAlignmentScaffold();

        alignToolRow.Controls.Add(_btnScaffolds, 0, 0);
        alignToolRow.Controls.Add(_btnUseHighlightForAlign, 1, 0);

        alignGrid.Controls.Add(alignInputRow, 0, 0);
        alignGrid.Controls.Add(alignToolRow, 0, 1);
        grpAlign.Controls.Add(alignGrid);
        advPanel.Controls.Add(grpAlign, 0, 2);

        tabAdvanced.Controls.Add(advPanel);
        return tabAdvanced;
    }

    private TableLayoutPanel BuildRightPane(float dpi, Font monoFont, Font smallFont)
    {
        var rightPane = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 6
        };
        rightPane.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        rightPane.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        rightPane.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        rightPane.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        rightPane.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        rightPane.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        rightPane.RowStyles.Add(new RowStyle(SizeType.AutoSize));

        var previewHeader = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 4, Margin = new Padding(0, 0, 0, 2) };
        previewHeader.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        previewHeader.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        previewHeader.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        previewHeader.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        previewHeader.Controls.Add(new Label { Text = "Live Preview", Font = Font, AutoSize = true, Anchor = AnchorStyles.Left }, 0, 0);
        _btnCanvasChecker = MakeBackdropButton("Checker", smallFont, dpi, PreviewBackdrop.Checkerboard);
        _btnCanvasWhite = MakeBackdropButton("White", smallFont, dpi, PreviewBackdrop.White);
        _btnCanvasDark = MakeBackdropButton("Dark", smallFont, dpi, PreviewBackdrop.DarkNavy);
        previewHeader.Controls.Add(_btnCanvasChecker, 1, 0);
        previewHeader.Controls.Add(_btnCanvasWhite, 2, 0);
        previewHeader.Controls.Add(_btnCanvasDark, 3, 0);
        rightPane.Controls.Add(previewHeader, 0, 0);

        _lblPreviewHint = new Label
        {
            Text = "Exact (@): Click atom/bond, dbl-click ring, drag (Shift+ add, Alt+ remove)",
            Font = smallFont,
            ForeColor = SystemColors.GrayText,
            Dock = DockStyle.Top,
            AutoSize = false,
            AutoEllipsis = true,
            Height = Math.Max(16, (int)(17 * dpi)),
            Margin = new Padding(0, 0, 0, 4)
        };
        rightPane.Controls.Add(_lblPreviewHint, 0, 1);

        _previewCanvas = new PreviewCanvasPanel(dpi) { Dock = DockStyle.Fill, MinimumSize = new Size((int)(280 * dpi), (int)(190 * dpi)) };
        _previewCanvas.AtomClicked += OnCanvasAtomClicked;
        _previewCanvas.BondClicked += OnCanvasBondClicked;
        _previewCanvas.AtomDoubleClicked += OnCanvasAtomDoubleClicked;
        _previewCanvas.AtomsMarqueeSelected += OnCanvasAtomsMarqueeSelected;
        rightPane.Controls.Add(_previewCanvas, 0, 2);

        _lblMeta = new Label
        {
            Text = "Rendering preview...",
            Font = smallFont,
            ForeColor = SystemColors.GrayText,
            Dock = DockStyle.Top,
            AutoSize = true,
            Margin = new Padding(0, 4, 0, 8)
        };
        rightPane.Controls.Add(_lblMeta, 0, 3);

        var styleBoxPanel = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 1, Margin = new Padding(0, 0, 0, 8) };
        styleBoxPanel.Controls.Add(new Label { Text = "Style String (key=value — synced both ways):", Font = Font, AutoSize = true, Margin = new Padding(0, 0, 0, 2) }, 0, 0);
        _txtStyle = new HintTextBox { Dock = DockStyle.Top, Font = monoFont, Placeholder = "Default (Standard CPK) — e.g., preset=acs bg=white rot=90" };
        _txtStyle.TextChanged += (_, _) => OnStyleTextEdited();
        styleBoxPanel.Controls.Add(_txtStyle, 0, 1);
        rightPane.Controls.Add(styleBoxPanel, 0, 4);

        var grpScope = new GroupBox
        {
            Text = "Apply To",
            Dock = DockStyle.Top,
            AutoSize = true,
            Padding = new Padding((int)(8 * dpi), (int)(4 * dpi), (int)(8 * dpi), (int)(6 * dpi))
        };
        var scopePanel = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, FlowDirection = FlowDirection.TopDown, WrapContents = false };
        _rbScopeSelected = new RadioButton { Text = _request.SelectionScopeLabel, AutoSize = true, Font = Font, Enabled = _request.HasSelection };
        _rbScopeAll = new RadioButton { Text = _request.AllScopeLabel, AutoSize = true, Font = Font };
        _chkPreservePerItem = new CheckBox
        {
            Text = "Keep per-item rot / align / highlight",
            AutoSize = true,
            Font = smallFont,
            Margin = new Padding((int)(16 * dpi), 2, 0, 0)
        };
        _rbScopeSelected.CheckedChanged += (_, _) => UpdatePreserveCheckboxState();
        _rbScopeAll.CheckedChanged += (_, _) => UpdatePreserveCheckboxState();
        _chkPreservePerItem.CheckedChanged += (_, _) => UpdatePreviewHintText();

        scopePanel.Controls.Add(_rbScopeSelected);
        scopePanel.Controls.Add(_rbScopeAll);
        scopePanel.Controls.Add(_chkPreservePerItem);
        grpScope.Controls.Add(scopePanel);
        rightPane.Controls.Add(grpScope, 0, 5);

        return rightPane;
    }

    private (TableLayoutPanel Bar, Button CancelButton) BuildBottomBar(float dpi)
    {
        var bottomBar = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            ColumnCount = 4,
            Margin = new Padding(0, (int)(10 * dpi), 0, 0)
        };
        bottomBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        bottomBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        bottomBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        bottomBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

        int btnH = Math.Max(28, (int)(30 * dpi));
        var btnReset = new Button
        {
            Text = "Reset Default",
            UseVisualStyleBackColor = true,
            AutoSize = true,
            MinimumSize = new Size(0, btnH),
            Height = btnH,
            Font = Font,
            Padding = new Padding(8, 0, 8, 0),
            Margin = Padding.Empty
        };
        btnReset.Click += (_, _) => ResetToDefault();

        var btnCancel = new Button
        {
            Text = "Cancel",
            UseVisualStyleBackColor = true,
            DialogResult = DialogResult.Cancel,
            Width = (int)(86 * dpi),
            Height = btnH,
            Font = Font,
            Margin = new Padding(0, 0, (int)(6 * dpi), 0)
        };
        _btnApply = new Button
        {
            Text = "Apply Style",
            UseVisualStyleBackColor = true,
            Width = (int)(110 * dpi),
            Height = btnH,
            Font = Font,
            Margin = Padding.Empty
        };
        _btnApply.Click += (_, _) => CommitAndClose();

        bottomBar.Controls.Add(btnReset, 0, 0);
        bottomBar.Controls.Add(btnCancel, 2, 0);
        bottomBar.Controls.Add(_btnApply, 3, 0);
        return (bottomBar, btnCancel);
    }

    private ContextMenuStrip BuildQueryPresetMenu(IReadOnlyList<StructureQueryPreset> presets, Action<string> onSelect)
    {
        var menu = new ContextMenuStrip { ShowImageMargin = false };
        string? lastCategory = null;
        foreach (var preset in presets)
        {
            if (lastCategory != null && !string.Equals(lastCategory, preset.Category, StringComparison.Ordinal))
                menu.Items.Add(new ToolStripSeparator());
            if (!string.Equals(lastCategory, preset.Category, StringComparison.Ordinal))
            {
                var header = new ToolStripMenuItem(preset.Category)
                {
                    Enabled = false,
                    ForeColor = Color.FromArgb(100, 116, 139)
                };
                menu.Items.Add(header);
                lastCategory = preset.Category;
            }

            var item = new ToolStripMenuItem(preset.Label)
            {
                ShortcutKeyDisplayString = preset.Query
            };
            var query = preset.Query;
            item.Click += (_, _) => onSelect(query);
            menu.Items.Add(item);
        }
        return menu;
    }

    private static Label MakeFieldLabel(string text, Font font, ContentAlignment align = ContentAlignment.MiddleLeft) =>
        new() { Text = text, Font = font, AutoSize = true, TextAlign = align, Anchor = AnchorStyles.Left | AnchorStyles.Right };

    private static Button MakeStandardButton(string text, Font font, int height) => new()
    {
        Text = text,
        Font = font,
        UseVisualStyleBackColor = true,
        Dock = DockStyle.Fill,
        Height = height,
        Padding = Padding.Empty
    };

    private static ColorSwatchButton MakeSwatchButton(string text, Font font, float dpi) => new(dpi)
    {
        Text = text,
        Font = font,
        Dock = DockStyle.Fill,
        Height = (int)(26 * dpi)
    };

    private RadioButton MakeBackdropButton(string text, Font font, float dpi, PreviewBackdrop backdrop)
    {
        var b = new RadioButton
        {
            Appearance = Appearance.Button,
            AutoCheck = false,
            UseVisualStyleBackColor = true,
            Text = text,
            TextAlign = ContentAlignment.MiddleCenter,
            Font = font,
            AutoSize = true,
            MinimumSize = new Size((int)(56 * dpi), (int)(24 * dpi)),
            Margin = new Padding(3, 0, 0, 0),
            Tag = backdrop
        };
        b.Click += (_, _) =>
        {
            _userPickedBackdrop = true;
            SetBackdrop(backdrop);
        };
        return b;
    }
}
