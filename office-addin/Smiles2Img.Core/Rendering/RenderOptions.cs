using System;
using System.Collections.Generic;
using System.Globalization;

namespace Smiles2Img.Rendering;

public enum StylePresetId
{
    Default = 0,
    Acs = 1,
    Wiley = 2,
    Patent = 3,
    Slide = 4,
    Dark = 5,
    DarkMono = 6,
    AcsColor = 7,
    Textbook = 8,
    Expanded = 9
}

public enum ColorTheme
{
    Color = 0,
    Bw = 1,
    Dark = 2,
    DarkMono = 3
}

public enum CarbonLabelMode
{
    Skeletal = 0,
    Methyl = 1,
    All = 2
}

public sealed partial class RenderOptions
{
    public const double DefaultRelativeThickness = 1.5;
    public const double DefaultBondLength = 80.0;
    public const double DefaultBondSpacingPercent = 18.0;
    public const int DefaultMarginPx = 30;

    private static readonly char[] WhitespaceSeparators = [' ', '\t', '\r', '\n'];

    public static RenderOptions Default => new();

    public StylePresetId Preset { get; set; } = StylePresetId.Default;
    public ColorTheme Theme { get; set; } = ColorTheme.Color;

    public bool Color
    {
        get => Theme is ColorTheme.Color or ColorTheme.Dark;
        set
        {
            if (value)
            {
                if (Theme is ColorTheme.Bw or ColorTheme.DarkMono)
                    Theme = ColorTheme.Color;
            }
            else
            {
                if (Theme == ColorTheme.Color)
                    Theme = ColorTheme.Bw;
                else if (Theme == ColorTheme.Dark)
                    Theme = ColorTheme.DarkMono;
            }
        }
    }

    public bool DarkPastelPalette => Theme == ColorTheme.Dark;
    public string? BaseColor { get; set; }
    public bool AtomNumbers { get; set; }
    public bool StereoLabels { get; set; }
    public bool EnhancedStereo { get; set; }
    public bool UnfoldHydrogens { get; set; }
    public CarbonLabelMode? CarbonMode { get; set; }

    public bool AllCarbons
    {
        get => CarbonMode == CarbonLabelMode.All;
        set => CarbonMode = value ? CarbonLabelMode.All : (CarbonMode == CarbonLabelMode.All ? null : CarbonMode);
    }

    public string? Background { get; set; } = "transparent";
    public string? Transform { get; set; }
    public List<string> HighlightQueries { get; } = new();
    public string? HighlightColor { get; set; }
    public string? AlignScaffold { get; set; }
    public double? RelativeThickness { get; set; }
    public double? BondLength { get; set; }
    public double? BondSpacingPercent { get; set; }
    public int? MarginPx { get; set; }
    public bool CenterDoubleBondWhenStereoAdjacent { get; set; }

    public double EffectiveThickness => RelativeThickness ?? DefaultRelativeThickness;
    public double EffectiveBondLength => BondLength ?? DefaultBondLength;
    public double EffectiveBondSpacingPercent => BondSpacingPercent ?? DefaultBondSpacingPercent;
    public int EffectiveMarginPx => MarginPx ?? DefaultMarginPx;

    public string? HighlightQuery
    {
        get => HighlightQueries.Count > 0 ? HighlightQueries[0] : null;
        set
        {
            HighlightQueries.Clear();
            if (!string.IsNullOrWhiteSpace(value))
                HighlightQueries.Add(value!.Trim());
        }
    }

    public void AddHighlightQuery(string? query)
    {
        if (string.IsNullOrWhiteSpace(query)) return;
        var trimmed = query!.Trim();
        if (!HighlightQueries.Contains(trimmed))
            HighlightQueries.Add(trimmed);
    }

    public RenderOptions Clone()
    {
        var copy = new RenderOptions
        {
            Preset = Preset,
            Theme = Theme,
            BaseColor = BaseColor,
            AtomNumbers = AtomNumbers,
            StereoLabels = StereoLabels,
            EnhancedStereo = EnhancedStereo,
            UnfoldHydrogens = UnfoldHydrogens,
            CarbonMode = CarbonMode,
            Background = Background,
            Transform = Transform,
            HighlightColor = HighlightColor,
            AlignScaffold = AlignScaffold,
            RelativeThickness = RelativeThickness,
            BondLength = BondLength,
            BondSpacingPercent = BondSpacingPercent,
            MarginPx = MarginPx,
            CenterDoubleBondWhenStereoAdjacent = CenterDoubleBondWhenStereoAdjacent
        };
        foreach (var q in HighlightQueries)
            copy.HighlightQueries.Add(q);
        return copy;
    }

    public static RenderOptions CreatePresetDefaults(StylePresetId preset)
    {
        var opts = new RenderOptions();
        ApplyPresetTo(opts, preset, resetBackground: true);
        return opts;
    }

    public static void ApplyPresetTo(RenderOptions options, StylePresetId preset, bool resetBackground = false)
    {
        bool wasExpanded = options.Preset == StylePresetId.Expanded;
        var def = StylePresetRegistry.Get(preset);
        options.Preset = def.Id;
        if (resetBackground)
            options.Background = "transparent";

        if (def.UnfoldHydrogens)
            options.UnfoldHydrogens = true;
        else if (wasExpanded)
            options.UnfoldHydrogens = false;

        options.Theme = def.Theme;
        options.BaseColor = def.BaseColor;
        options.RelativeThickness = def.RelativeThickness;
        options.BondSpacingPercent = def.BondSpacingPercent;
        options.CarbonMode = def.CarbonMode;
        options.CenterDoubleBondWhenStereoAdjacent = def.CenterDoubleBondWhenStereoAdjacent;
    }

    public static string FormatPresetId(StylePresetId preset)
        => StylePresetRegistry.Get(preset).Token;

    public static bool TryParsePresetId(string? value, out StylePresetId preset)
    {
        if (StylePresetRegistry.TryGetByToken(value, out var def))
        {
            preset = def.Id;
            return true;
        }
        preset = StylePresetId.Default;
        return false;
    }

    public static string FormatTheme(ColorTheme theme) => theme switch
    {
        ColorTheme.Bw => "bw",
        ColorTheme.Dark => "dark",
        ColorTheme.DarkMono => "dark-mono",
        _ => "color"
    };

    public static string FormatCarbonMode(CarbonLabelMode mode) => mode switch
    {
        CarbonLabelMode.Methyl => "methyl",
        CarbonLabelMode.All => "all",
        _ => "skeletal"
    };

    public static double ParseRotationDegrees(string? transform)
    {
        if (string.IsNullOrWhiteSpace(transform)) return 0.0;
        var s = transform!.Trim().ToLowerInvariant();
        if (s.StartsWith("rot", StringComparison.Ordinal) &&
            double.TryParse(s.Substring(3), NumberStyles.Float, CultureInfo.InvariantCulture, out var deg) &&
            !double.IsNaN(deg) && !double.IsInfinity(deg))
        {
            return deg;
        }
        return 0.0;
    }
}
