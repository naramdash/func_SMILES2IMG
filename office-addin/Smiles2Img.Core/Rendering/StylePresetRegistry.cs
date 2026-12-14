using System;
using System.Collections.Generic;
using System.Linq;

namespace Smiles2Img.Rendering;

/// <summary>
/// Metadata and rendering default definition for a single style preset.
/// </summary>
public sealed class StylePresetDefinition
{
    public StylePresetId Id { get; }
    public string Token { get; }
    public string StyleString { get; }
    public string RibbonTag { get; }
    public string RibbonButtonSuffix { get; }
    public string RibbonOnAction { get; }
    public string? IconBaseName { get; }
    public string MenuLabel { get; }
    public string ShortLabel { get; }
    public string RibbonSupertip { get; }
    public string EditorTooltip { get; }
    public bool IsQuickPreset { get; }
    public int RibbonColumn { get; }
    public int EditorRow { get; }
    public int EditorCol { get; }

    public ColorTheme Theme { get; }
    public string? BaseColor { get; }
    public double? RelativeThickness { get; }
    public double? BondSpacingPercent { get; }
    public CarbonLabelMode? CarbonMode { get; }
    public bool UnfoldHydrogens { get; }
    public bool CenterDoubleBondWhenStereoAdjacent { get; }

    internal StylePresetDefinition(
        StylePresetId id,
        string token,
        string styleString,
        string ribbonTag,
        string ribbonButtonSuffix,
        string ribbonOnAction,
        string? iconBaseName,
        string menuLabel,
        string shortLabel,
        string ribbonSupertip,
        string editorTooltip,
        bool isQuickPreset,
        int ribbonColumn,
        int editorRow,
        int editorCol,
        ColorTheme theme,
        string? baseColor,
        double? relativeThickness,
        double? bondSpacingPercent,
        CarbonLabelMode? carbonMode,
        bool unfoldHydrogens,
        bool centerDoubleBondWhenStereoAdjacent)
    {
        Id = id;
        Token = token;
        StyleString = styleString;
        RibbonTag = ribbonTag;
        RibbonButtonSuffix = ribbonButtonSuffix;
        RibbonOnAction = ribbonOnAction;
        IconBaseName = iconBaseName;
        MenuLabel = menuLabel;
        ShortLabel = shortLabel;
        RibbonSupertip = ribbonSupertip;
        EditorTooltip = editorTooltip;
        IsQuickPreset = isQuickPreset;
        RibbonColumn = ribbonColumn;
        EditorRow = editorRow;
        EditorCol = editorCol;
        Theme = theme;
        BaseColor = baseColor;
        RelativeThickness = relativeThickness;
        BondSpacingPercent = bondSpacingPercent;
        CarbonMode = carbonMode;
        UnfoldHydrogens = unfoldHydrogens;
        CenterDoubleBondWhenStereoAdjacent = centerDoubleBondWhenStereoAdjacent;
    }
}

/// <summary>
/// Single source of truth (SSOT) registry for all Style Presets across rendering defaults,
/// token serialization, Ribbon XML generation, custom icon loading, and StyleEditorDialog UI.
/// </summary>
public static class StylePresetRegistry
{
    public static readonly IReadOnlyList<StylePresetDefinition> All =
    [
        new(StylePresetId.Default, "default", "", "standard", "StylePresetStandard", "OnStylePresetStandard", "preset-standard",
            "Standard Color", "Standard",
            "Applies the default CPK color palette on a transparent background (resets style preset tokens).",
            "Default IUPAC CPK color on transparent background (weight 1.5)",
            isQuickPreset: true, ribbonColumn: 0, editorRow: 0, editorCol: 0,
            ColorTheme.Color, null, null, null, null, false, false),

        new(StylePresetId.Acs, "acs", "preset=acs", "acs", "StylePresetAcs", "OnStylePresetAcs", "preset-acs",
            "ACS Journal (1996 B&W)", "ACS 1996",
            "Applies crisp black-and-white ACS Document 1996 journal proportions (preset=acs).",
            "ACS Document 1996 pure B&W (thin 1.0, 18% spacing) for journal submissions",
            isQuickPreset: true, ribbonColumn: 0, editorRow: 0, editorCol: 1,
            ColorTheme.Bw, null, 1.0, 18.0, null, false, true),

        new(StylePresetId.AcsColor, "acs-color", "preset=acs-color", "acs-color", "StylePresetAcsColor", "OnStylePresetAcsColor", "preset-acs-color",
            "ACS Journal (1996 Color)", "ACS Color",
            "Applies ACS Document 1996 proportions with CPK heteroatom colors for theses, TOCs, and color journals (preset=acs-color).",
            "ACS Document 1996 thin geometry (1.0) with CPK heteroatom colors for theses, TOCs & color journals",
            isQuickPreset: true, ribbonColumn: 0, editorRow: 0, editorCol: 2,
            ColorTheme.Color, null, 1.0, 18.0, null, false, true),

        new(StylePresetId.Wiley, "wiley", "preset=wiley", "wiley", "StylePresetWiley", "", null,
            "Wiley Journal (B&W)", "Wiley",
            "Applies Wiley journal monochrome proportions (preset=wiley).",
            "Wiley journal monochrome proportions (1.25 thickness, 18% spacing)",
            isQuickPreset: false, ribbonColumn: -1, editorRow: -1, editorCol: -1,
            ColorTheme.Bw, null, 1.25, 18.0, null, false, true),

        new(StylePresetId.Patent, "patent", "preset=patent", "patent", "StylePresetPatent", "OnStylePresetPatent", "preset-patent",
            "Patent (Bold B&W)", "Patent",
            "Applies bold black-and-white patent drawing strokes with terminal methyl labels (preset=patent).",
            "USPTO/EPO/KIPO bold B&W (1.8 thickness, 20% spacing, terminal CH3)",
            isQuickPreset: true, ribbonColumn: 1, editorRow: 1, editorCol: 0,
            ColorTheme.Bw, null, 1.8, 20.0, CarbonLabelMode.Methyl, false, true),

        new(StylePresetId.Textbook, "textbook", "preset=textbook", "textbook", "StylePresetTextbook", "OnStylePresetTextbook", "preset-textbook",
            "Textbook (All-C Color)", "Textbook",
            "Displays explicit carbon labels (CH3/CH2/CH/C) in CPK color for textbooks and lecture notes (preset=textbook).",
            "Classroom & general chemistry CPK color with all carbons/CH3/CH2 shown (carbon=all)",
            isQuickPreset: true, ribbonColumn: 1, editorRow: 1, editorCol: 1,
            ColorTheme.Color, null, null, 18.0, CarbonLabelMode.All, false, false),

        new(StylePresetId.Expanded, "expanded", "preset=expanded", "expanded", "StylePresetExpanded", "OnStylePresetExpanded", "preset-expanded",
            "Exam / Expanded (Full H B&W)", "Exam / Full H",
            "Expands all carbon atoms and explicit C-H bonds in bold black-and-white for exams and worksheets (preset=expanded).",
            "High-school exam & general chemistry expanded B&W (1.4 thickness, all C & explicit -H bonds)",
            isQuickPreset: true, ribbonColumn: 1, editorRow: 1, editorCol: 2,
            ColorTheme.Bw, null, 1.4, 18.0, CarbonLabelMode.All, true, false),

        new(StylePresetId.Slide, "slide", "preset=slide", "slide", "StylePresetSlide", "OnStylePresetSlide", "preset-slide",
            "Presentation (Bold Color)", "Slide Bold",
            "Applies bold high-contrast CPK strokes suited for light slides and posters (preset=slide).",
            "Bold CPK color (2.0) for bright slides & posters",
            isQuickPreset: true, ribbonColumn: 2, editorRow: 2, editorCol: 0,
            ColorTheme.Color, null, 2.0, 18.0, null, false, false),

        new(StylePresetId.Dark, "dark", "preset=dark", "dark", "StylePresetDark", "OnStylePresetDark", "preset-dark",
            "Dark Slide (Pastel Color)", "Dark Pastel",
            "Applies pastel CPK colors with white carbon bonds on a transparent background for dark slides (preset=dark).",
            "High-contrast pastel CPK + white carbon bonds for dark slides",
            isQuickPreset: true, ribbonColumn: 2, editorRow: 2, editorCol: 1,
            ColorTheme.Dark, "white", 2.0, 18.0, null, false, false),

        new(StylePresetId.DarkMono, "dark-mono", "preset=dark-mono", "dark-mono", "StylePresetDarkMono", "OnStylePresetDarkMono", "preset-dark-mono",
            "Dark Slide (Pure White)", "Dark White",
            "Applies pure white monochrome strokes on a transparent background for dark slides and projectors (preset=dark-mono).",
            "Pure white monochrome + bold bonds for projectors & chalkboards",
            isQuickPreset: true, ribbonColumn: 2, editorRow: 2, editorCol: 2,
            ColorTheme.DarkMono, "white", 2.0, 18.0, null, false, false)
    ];

    public static readonly IReadOnlyList<StylePresetDefinition> QuickPresets =
        All.Where(p => p.IsQuickPreset).ToArray();

    private static readonly Dictionary<StylePresetId, StylePresetDefinition> ById;
    private static readonly Dictionary<string, StylePresetDefinition> ByToken;
    private static readonly Dictionary<string, StylePresetDefinition> ByRibbonTag;
    // Ordered longest-suffix-first so "StylePresetAcsColor" matches before "StylePresetAcs" and "StylePresetDarkMono" before "StylePresetDark".
    private static readonly StylePresetDefinition[] QuickBySuffixDesc;

    static StylePresetRegistry()
    {
        ById = new Dictionary<StylePresetId, StylePresetDefinition>(All.Count);
        ByToken = new Dictionary<string, StylePresetDefinition>(All.Count, StringComparer.OrdinalIgnoreCase);
        ByRibbonTag = new Dictionary<string, StylePresetDefinition>(All.Count, StringComparer.OrdinalIgnoreCase);

        foreach (var def in All)
        {
            ById[def.Id] = def;
            ByToken[def.Token] = def;
            if (def.IsQuickPreset)
                ByRibbonTag[def.RibbonTag] = def;
        }

        QuickBySuffixDesc = QuickPresets
            .OrderByDescending(p => p.RibbonButtonSuffix.Length)
            .ToArray();
    }

    public static StylePresetDefinition Get(StylePresetId id)
        => ById.TryGetValue(id, out var def) ? def : ById[StylePresetId.Default];

    public static bool TryGetByToken(string? token, out StylePresetDefinition definition)
    {
        if (!string.IsNullOrWhiteSpace(token) && ByToken.TryGetValue(token!.Trim(), out var found))
        {
            definition = found;
            return true;
        }
        definition = ById[StylePresetId.Default];
        return false;
    }

    public static bool TryResolveFromRibbonControl(string? controlTag, string? controlId, out StylePresetId preset)
    {
        if (!string.IsNullOrWhiteSpace(controlTag) && ByRibbonTag.TryGetValue(controlTag!.Trim(), out var byTag))
        {
            preset = byTag.Id;
            return true;
        }

        if (!string.IsNullOrWhiteSpace(controlId))
        {
            var id = controlId!.Trim();
            foreach (var def in QuickBySuffixDesc)
            {
                if (id.EndsWith(def.RibbonButtonSuffix, StringComparison.OrdinalIgnoreCase))
                {
                    preset = def.Id;
                    return true;
                }
            }
        }

        preset = StylePresetId.Default;
        return false;
    }
}
