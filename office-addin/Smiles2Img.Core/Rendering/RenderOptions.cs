using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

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

public sealed class RenderOptions
{
    public const double DefaultRelativeThickness = 1.5;
    public const double DefaultBondLength = 80.0;
    public const double DefaultBondSpacingPercent = 18.0;
    public const int DefaultMarginPx = 30;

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
        options.Preset = preset;
        if (resetBackground)
            options.Background = "transparent";

        if (preset == StylePresetId.Expanded)
            options.UnfoldHydrogens = true;
        else if (wasExpanded)
            options.UnfoldHydrogens = false;

        switch (preset)
        {
            case StylePresetId.Default:
                options.Theme = ColorTheme.Color;
                options.BaseColor = null;
                options.RelativeThickness = null;
                options.BondSpacingPercent = null;
                options.CarbonMode = null;
                options.CenterDoubleBondWhenStereoAdjacent = false;
                break;

            case StylePresetId.Acs:
                options.Theme = ColorTheme.Bw;
                options.BaseColor = null;
                options.RelativeThickness = 1.0;
                options.BondSpacingPercent = 18.0;
                options.CarbonMode = null;
                options.CenterDoubleBondWhenStereoAdjacent = true;
                break;

            case StylePresetId.AcsColor:
                options.Theme = ColorTheme.Color;
                options.BaseColor = null;
                options.RelativeThickness = 1.0;
                options.BondSpacingPercent = 18.0;
                options.CarbonMode = null;
                options.CenterDoubleBondWhenStereoAdjacent = true;
                break;

            case StylePresetId.Wiley:
                options.Theme = ColorTheme.Bw;
                options.BaseColor = null;
                options.RelativeThickness = 1.25;
                options.BondSpacingPercent = 18.0;
                options.CarbonMode = null;
                options.CenterDoubleBondWhenStereoAdjacent = true;
                break;

            case StylePresetId.Patent:
                options.Theme = ColorTheme.Bw;
                options.BaseColor = null;
                options.RelativeThickness = 1.8;
                options.BondSpacingPercent = 20.0;
                options.CarbonMode = CarbonLabelMode.Methyl;
                options.CenterDoubleBondWhenStereoAdjacent = true;
                break;

            case StylePresetId.Textbook:
                options.Theme = ColorTheme.Color;
                options.BaseColor = null;
                options.RelativeThickness = null;
                options.BondSpacingPercent = 18.0;
                options.CarbonMode = CarbonLabelMode.All;
                options.CenterDoubleBondWhenStereoAdjacent = false;
                break;

            case StylePresetId.Expanded:
                options.Theme = ColorTheme.Bw;
                options.BaseColor = null;
                options.RelativeThickness = 1.4;
                options.BondSpacingPercent = 18.0;
                options.CarbonMode = CarbonLabelMode.All;
                options.CenterDoubleBondWhenStereoAdjacent = false;
                break;

            case StylePresetId.Slide:
                options.Theme = ColorTheme.Color;
                options.BaseColor = null;
                options.RelativeThickness = 2.0;
                options.BondSpacingPercent = 18.0;
                options.CarbonMode = null;
                options.CenterDoubleBondWhenStereoAdjacent = false;
                break;

            case StylePresetId.Dark:
                options.Theme = ColorTheme.Dark;
                options.BaseColor = "white";
                options.RelativeThickness = 2.0;
                options.BondSpacingPercent = 18.0;
                options.CarbonMode = null;
                options.CenterDoubleBondWhenStereoAdjacent = false;
                break;

            case StylePresetId.DarkMono:
                options.Theme = ColorTheme.DarkMono;
                options.BaseColor = "white";
                options.RelativeThickness = 2.0;
                options.BondSpacingPercent = 18.0;
                options.CarbonMode = null;
                options.CenterDoubleBondWhenStereoAdjacent = false;
                break;
        }
    }

    public static string FormatPresetId(StylePresetId preset) => preset switch
    {
        StylePresetId.Acs => "acs",
        StylePresetId.AcsColor => "acs-color",
        StylePresetId.Wiley => "wiley",
        StylePresetId.Patent => "patent",
        StylePresetId.Textbook => "textbook",
        StylePresetId.Expanded => "expanded",
        StylePresetId.Slide => "slide",
        StylePresetId.Dark => "dark",
        StylePresetId.DarkMono => "dark-mono",
        _ => "default"
    };

    public static bool TryParsePresetId(string? value, out StylePresetId preset)
    {
        switch ((value ?? "").Trim().ToLowerInvariant())
        {
            case "default":
                preset = StylePresetId.Default;
                return true;
            case "acs":
                preset = StylePresetId.Acs;
                return true;
            case "acs-color":
                preset = StylePresetId.AcsColor;
                return true;
            case "wiley":
                preset = StylePresetId.Wiley;
                return true;
            case "patent":
                preset = StylePresetId.Patent;
                return true;
            case "textbook":
                preset = StylePresetId.Textbook;
                return true;
            case "expanded":
                preset = StylePresetId.Expanded;
                return true;
            case "slide":
                preset = StylePresetId.Slide;
                return true;
            case "dark":
                preset = StylePresetId.Dark;
                return true;
            case "dark-mono":
                preset = StylePresetId.DarkMono;
                return true;
            default:
                preset = StylePresetId.Default;
                return false;
        }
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

    public string ToKeyString()
    {
        var themeTag = Theme switch
        {
            ColorTheme.Bw => "BW",
            ColorTheme.Dark => "DARK",
            ColorTheme.DarkMono => "DMONO",
            _ => "C"
        };

        var parts = new List<string>(16) { themeTag };

        var normInk = NormalizeInkForKey(Theme, BaseColor);
        if (!string.IsNullOrEmpty(normInk))
            parts.Add("INK-" + normInk);
        if (AtomNumbers)
            parts.Add("NUM");
        if (StereoLabels)
            parts.Add("CIP");
        if (EnhancedStereo)
            parts.Add("ABS");
        if (UnfoldHydrogens)
            parts.Add("H");
        if (CarbonMode.HasValue)
            parts.Add("CARB-" + FormatCarbonMode(CarbonMode.Value).ToUpperInvariant());
        if (!string.IsNullOrWhiteSpace(Background) && !string.Equals(Background, "transparent", StringComparison.OrdinalIgnoreCase))
            parts.Add("BG-" + Background!.Trim().ToLowerInvariant());
        if (!string.IsNullOrWhiteSpace(Transform))
            parts.Add("TR-" + Transform!.Trim().ToLowerInvariant());
        if (HighlightQueries.Count == 1)
            parts.Add("HL-" + ComputeHashHex(HighlightQueries[0]));
        else if (HighlightQueries.Count > 1)
            parts.Add("HL-" + ComputeHashHex(string.Join("\n", HighlightQueries)));
        if (!string.IsNullOrWhiteSpace(HighlightColor))
            parts.Add("HLC-" + HighlightColor!.Trim().ToLowerInvariant());
        if (!string.IsNullOrWhiteSpace(AlignScaffold))
            parts.Add("ALN-" + ComputeHashHex(AlignScaffold!.Trim()));
        if (Math.Abs(EffectiveThickness - DefaultRelativeThickness) > 1e-6)
            parts.Add("THK-" + EffectiveThickness.ToString("0.##", CultureInfo.InvariantCulture));
        if (Math.Abs(EffectiveBondLength - DefaultBondLength) > 1e-6)
            parts.Add("BL-" + EffectiveBondLength.ToString("0.##", CultureInfo.InvariantCulture));
        if (Math.Abs(EffectiveBondSpacingPercent - DefaultBondSpacingPercent) > 1e-6)
            parts.Add("SPC-" + EffectiveBondSpacingPercent.ToString("0.##", CultureInfo.InvariantCulture));
        if (EffectiveMarginPx != DefaultMarginPx)
            parts.Add("MRG-" + EffectiveMarginPx.ToString(CultureInfo.InvariantCulture));
        if (CenterDoubleBondWhenStereoAdjacent)
            parts.Add("CDBL");

        return string.Join("_", parts);
    }

    /// <summary>
    /// Serializes this RenderOptions instance into the minimal canonical v2.1 'key=value' string
    /// relative to <see cref="Preset"/>. Guarantees TryParse(ToMinimalStyleString()).ToKeyString() == ToKeyString()
    /// (excluding the separate 3rd [highlight] argument).
    /// </summary>
    public string ToMinimalStyleString()
    {
        var baseline = CreatePresetDefaults(Preset);
        var tokens = new List<string>(12);

        if (Preset != StylePresetId.Default)
            tokens.Add("preset=" + FormatPresetId(Preset));

        var effectiveTheme = Theme;
        var expectedInk = baseline.BaseColor;
        if (effectiveTheme != baseline.Theme)
        {
            tokens.Add("theme=" + FormatTheme(effectiveTheme));
            expectedInk = effectiveTheme is ColorTheme.Dark or ColorTheme.DarkMono ? "white" : null;
        }

        if (!AreInksEquivalent(BaseColor, expectedInk))
        {
            var inkOut = string.IsNullOrWhiteSpace(BaseColor) ? "black" : BaseColor!.Trim().ToLowerInvariant();
            tokens.Add("ink=" + inkOut);
        }

        var normBg = string.IsNullOrWhiteSpace(Background) ? "transparent" : Background!.Trim().ToLowerInvariant();
        if (normBg != "transparent")
            tokens.Add("bg=" + normBg);

        if (!string.IsNullOrWhiteSpace(HighlightColor))
            tokens.Add("hl-color=" + HighlightColor!.Trim().ToLowerInvariant());

        if (Math.Abs(EffectiveThickness - baseline.EffectiveThickness) > 1e-6)
        {
            string wToken;
            if (Math.Abs(EffectiveThickness - 1.0) < 1e-6) wToken = "thin";
            else if (Math.Abs(EffectiveThickness - DefaultRelativeThickness) < 1e-6) wToken = "normal";
            else if (Math.Abs(EffectiveThickness - 2.0) < 1e-6) wToken = "bold";
            else wToken = EffectiveThickness.ToString("0.##", CultureInfo.InvariantCulture);
            tokens.Add("weight=" + wToken);
        }

        if (Math.Abs(EffectiveBondLength - baseline.EffectiveBondLength) > 1e-6)
        {
            string sToken;
            if (Math.Abs(EffectiveBondLength - 48.0) < 1e-6) sToken = "compact";
            else if (Math.Abs(EffectiveBondLength - DefaultBondLength) < 1e-6) sToken = "normal";
            else if (Math.Abs(EffectiveBondLength - 120.0) < 1e-6) sToken = "hd";
            else sToken = EffectiveBondLength.ToString("0.##", CultureInfo.InvariantCulture);
            tokens.Add("size=" + sToken);
        }

        if (Math.Abs(EffectiveBondSpacingPercent - baseline.EffectiveBondSpacingPercent) > 1e-6)
            tokens.Add("spacing=" + EffectiveBondSpacingPercent.ToString("0.##", CultureInfo.InvariantCulture));

        if (EffectiveMarginPx != baseline.EffectiveMarginPx)
            tokens.Add("margin=" + EffectiveMarginPx.ToString(CultureInfo.InvariantCulture));

        if (CarbonMode != baseline.CarbonMode)
        {
            var modeToEmit = CarbonMode ?? CarbonLabelMode.Skeletal;
            tokens.Add("carbon=" + FormatCarbonMode(modeToEmit));
        }

        var labels = new List<string>(5);
        bool needLabelReset = baseline.UnfoldHydrogens && !UnfoldHydrogens;
        if (needLabelReset) labels.Add("none");
        if (StereoLabels) labels.Add("stereo");
        if (AtomNumbers) labels.Add("num");
        if (UnfoldHydrogens && !baseline.UnfoldHydrogens) labels.Add("h");
        if (EnhancedStereo) labels.Add("abs");
        if (labels.Count > 0)
            tokens.Add("label=" + string.Join(",", labels));

        if (!string.IsNullOrWhiteSpace(Transform))
        {
            var deg = ParseRotationDegrees(Transform);
            if (Math.Abs(deg) >= 1e-9)
                tokens.Add("rot=" + deg.ToString("0.##", CultureInfo.InvariantCulture));
        }

        if (!string.IsNullOrWhiteSpace(AlignScaffold))
            tokens.Add("align=" + AlignScaffold!.Trim());

        return string.Join(" ", tokens);
    }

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

    private static string NormalizeInkForKey(ColorTheme theme, string? baseColor)
    {
        var defaultInk = theme is ColorTheme.Dark or ColorTheme.DarkMono ? "white" : "black";
        var actual = string.IsNullOrWhiteSpace(baseColor) ? "black" : baseColor!.Trim().ToLowerInvariant();
        if (actual == defaultInk) return "";
        if (actual == "#000000" && defaultInk == "black") return "";
        if (actual == "#ffffff" && defaultInk == "white") return "";
        return actual;
    }

    private static bool AreInksEquivalent(string? actualInk, string? expectedInk)
    {
        var a = CanonicalInk(actualInk);
        var e = CanonicalInk(expectedInk);
        return string.Equals(a, e, StringComparison.OrdinalIgnoreCase);
    }

    private static string CanonicalInk(string? ink)
    {
        if (string.IsNullOrWhiteSpace(ink)) return "black";
        var s = ink!.Trim().ToLowerInvariant();
        if (s is "#000" or "#000000") return "black";
        if (s is "#fff" or "#ffffff") return "white";
        return s;
    }

    private static string ComputeHashHex(string text)
        => MoleculeRenderer.ComputeFnv1a64Hex(text);

    private static readonly char[] WhitespaceSeparators = [' ', '\t', '\r', '\n'];

    /// <summary>
    /// Strictly parses space-separated 'key=value' style text and optional space-separated highlight SMARTS.
    /// Allowed style keys (13): preset, theme, bg, ink, hl-color, weight, size, spacing, margin, carbon, label, rot, align.
    /// Repeated keys use last-wins semantics (CSS-like), except 'label=' which accumulates as a union (or resets with 'label=none').
    /// Returns false with a diagnostic message on any unrecognized key, bare flag, or invalid value.
    /// </summary>
    public static bool TryParse(string? styleText, string? highlightText, out RenderOptions options, out string? errorMessage)
    {
        options = new RenderOptions();
        errorMessage = null;

        if (!string.IsNullOrWhiteSpace(styleText))
        {
            var tokens = ExtractStyleTokens(styleText);
            foreach (var rawToken in tokens)
            {
                int eqIdx = rawToken.IndexOf('=');
                if (eqIdx <= 0 || eqIdx == rawToken.Length - 1)
                {
                    errorMessage = $"Invalid style token '{rawToken}'. Expected 'key=value' separated by spaces.";
                    return false;
                }

                var key = rawToken.Substring(0, eqIdx).ToLowerInvariant();
                var rawVal = rawToken.Substring(eqIdx + 1);
                var valLower = rawVal.ToLowerInvariant();

                switch (key)
                {
                    case "preset":
                        if (!TryParsePresetId(valLower, out var presetId))
                        {
                            errorMessage = $"Invalid preset value '{rawVal}'. Allowed: default, acs, acs-color, wiley, patent, textbook, expanded, slide, dark, dark-mono.";
                            return false;
                        }
                        ApplyPresetTo(options, presetId, resetBackground: false);
                        break;

                    case "theme":
                        switch (valLower)
                        {
                            case "color":
                                options.Theme = ColorTheme.Color;
                                options.BaseColor = null;
                                break;
                            case "bw":
                                options.Theme = ColorTheme.Bw;
                                options.BaseColor = null;
                                break;
                            case "dark":
                                options.Theme = ColorTheme.Dark;
                                options.BaseColor = "white";
                                break;
                            case "dark-mono":
                                options.Theme = ColorTheme.DarkMono;
                                options.BaseColor = "white";
                                break;
                            default:
                                errorMessage = $"Invalid theme value '{rawVal}'. Allowed: color, bw, dark, dark-mono.";
                                return false;
                        }
                        break;

                    case "bg":
                        if (valLower == "trans")
                        {
                            options.Background = "transparent";
                        }
                        else if (ColorHelper.TryNormalizeStrictColor(rawVal, out var normBg))
                        {
                            options.Background = normBg;
                        }
                        else
                        {
                            errorMessage = $"Invalid bg value '{rawVal}'. Expected 'trans', CSS color name, or '#RGB'/'#RRGGBB'.";
                            return false;
                        }
                        break;

                    case "ink":
                        if (ColorHelper.TryNormalizeStrictColor(rawVal, out var normInk))
                        {
                            options.BaseColor = normInk;
                        }
                        else
                        {
                            errorMessage = $"Invalid ink color '{rawVal}'. Expected CSS color name or '#RGB'/'#RRGGBB'.";
                            return false;
                        }
                        break;

                    case "hl-color":
                        if (ColorHelper.TryNormalizeStrictColor(rawVal, out var normHl))
                        {
                            options.HighlightColor = normHl;
                        }
                        else
                        {
                            errorMessage = $"Invalid hl-color value '{rawVal}'. Expected CSS color name or '#RGB'/'#RRGGBB'.";
                            return false;
                        }
                        break;

                    case "carbon":
                        switch (valLower)
                        {
                            case "skeletal":
                                options.CarbonMode = CarbonLabelMode.Skeletal;
                                break;
                            case "methyl":
                                options.CarbonMode = CarbonLabelMode.Methyl;
                                break;
                            case "all":
                                options.CarbonMode = CarbonLabelMode.All;
                                break;
                            default:
                                errorMessage = $"Invalid carbon value '{rawVal}'. Allowed: skeletal, methyl, all.";
                                return false;
                        }
                        break;

                    case "label":
                        var labelParts = rawVal.Split(',');
                        foreach (var rawPart in labelParts)
                        {
                            if (string.IsNullOrEmpty(rawPart))
                            {
                                errorMessage = $"Invalid empty entry in label value '{rawVal}'. Allowed: none, stereo, num, h, abs.";
                                return false;
                            }
                            switch (rawPart.ToLowerInvariant())
                            {
                                case "none":
                                    options.AtomNumbers = false;
                                    options.StereoLabels = false;
                                    options.UnfoldHydrogens = false;
                                    options.EnhancedStereo = false;
                                    break;
                                case "num":
                                    options.AtomNumbers = true;
                                    break;
                                case "stereo":
                                    options.StereoLabels = true;
                                    break;
                                case "h":
                                    options.UnfoldHydrogens = true;
                                    break;
                                case "abs":
                                    options.EnhancedStereo = true;
                                    break;
                                default:
                                    errorMessage = $"Invalid label value '{rawPart}'. Allowed: none, stereo, num, h, abs (use carbon=all for all carbons).";
                                    return false;
                            }
                        }
                        break;

                    case "weight":
                        if (valLower == "thin")
                        {
                            options.RelativeThickness = 1.0;
                        }
                        else if (valLower == "normal")
                        {
                            options.RelativeThickness = null;
                        }
                        else if (valLower == "bold")
                        {
                            options.RelativeThickness = 2.0;
                        }
                        else if (double.TryParse(rawVal, NumberStyles.Float, CultureInfo.InvariantCulture, out var wNum) &&
                                 !double.IsNaN(wNum) && !double.IsInfinity(wNum) && wNum >= 0.5 && wNum <= 3.0)
                        {
                            options.RelativeThickness = Math.Abs(wNum - DefaultRelativeThickness) < 1e-6 ? null : wNum;
                        }
                        else
                        {
                            errorMessage = $"Invalid weight value '{rawVal}'. Allowed: thin, normal, bold, or number 0.5–3.0.";
                            return false;
                        }
                        break;

                    case "size":
                        if (valLower == "compact")
                        {
                            options.BondLength = 48.0;
                        }
                        else if (valLower == "normal")
                        {
                            options.BondLength = null;
                        }
                        else if (valLower == "hd")
                        {
                            options.BondLength = 120.0;
                        }
                        else if (double.TryParse(rawVal, NumberStyles.Float, CultureInfo.InvariantCulture, out var sNum) &&
                                 !double.IsNaN(sNum) && !double.IsInfinity(sNum) && sNum >= 30.0 && sNum <= 200.0)
                        {
                            options.BondLength = Math.Abs(sNum - DefaultBondLength) < 1e-6 ? null : sNum;
                        }
                        else
                        {
                            errorMessage = $"Invalid size value '{rawVal}'. Allowed: compact, normal, hd, or number 30–200.";
                            return false;
                        }
                        break;

                    case "spacing":
                        if (double.TryParse(rawVal, NumberStyles.Float, CultureInfo.InvariantCulture, out var spc) &&
                            !double.IsNaN(spc) && !double.IsInfinity(spc) && spc >= 10.0 && spc <= 35.0)
                        {
                            options.BondSpacingPercent = spc;
                        }
                        else
                        {
                            errorMessage = $"Invalid spacing value '{rawVal}'. Expected a percentage number between 10 and 35.";
                            return false;
                        }
                        break;

                    case "margin":
                        if (int.TryParse(rawVal, NumberStyles.Integer, CultureInfo.InvariantCulture, out var mrg) &&
                            mrg >= 0 && mrg <= 80)
                        {
                            options.MarginPx = mrg == DefaultMarginPx ? null : mrg;
                        }
                        else
                        {
                            errorMessage = $"Invalid margin value '{rawVal}'. Expected an integer between 0 and 80 (px).";
                            return false;
                        }
                        break;

                    case "rot":
                        if (!double.TryParse(rawVal, NumberStyles.Float, CultureInfo.InvariantCulture, out var deg) ||
                            double.IsNaN(deg) || double.IsInfinity(deg) || Math.Abs(deg) > 3600.0)
                        {
                            errorMessage = $"Invalid rot angle '{rawVal}'. Expected a number between -3600 and 3600.";
                            return false;
                        }
                        options.Transform = Math.Abs(deg) < 1e-9
                            ? null
                            : "rot" + deg.ToString("0.##", CultureInfo.InvariantCulture);
                        break;

                    case "align":
                        // Preserve exact chemical capitalization for SMILES/SMARTS scaffold.
                        options.AlignScaffold = rawVal;
                        break;

                    default:
                        errorMessage = $"Unknown style key '{key}'. Allowed keys: preset, theme, bg, ink, hl-color, weight, size, spacing, margin, carbon, label, rot, align.";
                        return false;
                }
            }
        }

        if (!string.IsNullOrWhiteSpace(highlightText))
        {
            foreach (var query in highlightText!.Split(WhitespaceSeparators, StringSplitOptions.RemoveEmptyEntries))
            {
                if (IsAtomIndexToken(query) && !TryParseAtomIndexToken(query, out _, out var atomErr))
                {
                    errorMessage = atomErr;
                    return false;
                }
                options.AddHighlightQuery(query);
            }
        }

        return true;
    }

    private const int MaxAtomHighlightIndex = 65536;
    private const int MaxAtomHighlightRangeSpan = 4096;

    /// <summary>
    /// Returns true if a single whitespace-delimited highlight token uses exact 1-based atom selection syntax (<c>@1-6,12</c>).
    /// </summary>
    public static bool IsAtomIndexToken(string? token)
    {
        if (string.IsNullOrWhiteSpace(token)) return false;
        return token!.Trim()[0] == '@';
    }

    /// <summary>
    /// Returns true when <paramref name="highlightText"/> contains at least one token and every token is an <c>@</c> atom-index selector.
    /// </summary>
    public static bool IsPureAtomIndexHighlight(string? highlightText)
    {
        if (string.IsNullOrWhiteSpace(highlightText)) return false;
        var tokens = highlightText!.Split(WhitespaceSeparators, StringSplitOptions.RemoveEmptyEntries);
        if (tokens.Length == 0) return false;
        foreach (var token in tokens)
        {
            if (!IsAtomIndexToken(token)) return false;
        }
        return true;
    }

    /// <summary>
    /// Returns true when <paramref name="highlightText"/> contains at least one <c>@</c> atom-index selector token.
    /// </summary>
    public static bool ContainsAtomIndexHighlight(string? highlightText)
    {
        if (string.IsNullOrWhiteSpace(highlightText)) return false;
        foreach (var token in highlightText!.Split(WhitespaceSeparators, StringSplitOptions.RemoveEmptyEntries))
        {
            if (IsAtomIndexToken(token)) return true;
        }
        return false;
    }

    /// <summary>
    /// Strictly parses a 1-based exact atom highlight selector token such as <c>@5</c>, <c>@1,2,5</c>, or <c>@1-6,13-15</c>
    /// into 0-based atom indices matching Indigo's 1-based <c>label=num</c> numbering.
    /// </summary>
    public static bool TryParseAtomIndexToken(string? token, out HashSet<int> zeroBasedIndices, out string? errorMessage)
    {
        zeroBasedIndices = new HashSet<int>();
        errorMessage = null;

        if (string.IsNullOrWhiteSpace(token))
        {
            errorMessage = "Empty atom highlight selector.";
            return false;
        }

        var trimmed = token!.Trim();
        if (trimmed.Length < 2 || trimmed[0] != '@')
        {
            errorMessage = $"Invalid atom highlight selector '{trimmed}'. Expected 1-based indices such as '@1-6,12'.";
            return false;
        }

        var body = trimmed.Substring(1);
        var parts = body.Split(',');
        foreach (var rawPart in parts)
        {
            if (string.IsNullOrEmpty(rawPart))
            {
                errorMessage = $"Invalid empty entry in atom highlight selector '{trimmed}'. Expected 1-based indices such as '@1-6,12'.";
                return false;
            }

            int dashIdx = rawPart.IndexOf('-');
            if (dashIdx < 0)
            {
                if (!TryParsePositiveAtomNumber(rawPart, out int oneBased))
                {
                    errorMessage = $"Invalid highlight atom index '{rawPart}' in '{trimmed}'. Expected positive 1-based integers (e.g., '@1-6,12').";
                    return false;
                }
                zeroBasedIndices.Add(oneBased - 1);
            }
            else
            {
                if (dashIdx == 0 || dashIdx == rawPart.Length - 1 || rawPart.IndexOf('-', dashIdx + 1) >= 0)
                {
                    errorMessage = $"Invalid highlight atom range '{rawPart}' in '{trimmed}'. Expected 'start-end' (e.g., '@1-6').";
                    return false;
                }

                var startStr = rawPart.Substring(0, dashIdx);
                var endStr = rawPart.Substring(dashIdx + 1);
                if (!TryParsePositiveAtomNumber(startStr, out int startOneBased) ||
                    !TryParsePositiveAtomNumber(endStr, out int endOneBased) ||
                    endOneBased < startOneBased)
                {
                    errorMessage = $"Invalid highlight atom range '{rawPart}' in '{trimmed}'. Start must be <= end and >= 1.";
                    return false;
                }

                if (endOneBased - startOneBased > MaxAtomHighlightRangeSpan)
                {
                    errorMessage = $"Atom highlight range '{rawPart}' exceeds maximum span ({MaxAtomHighlightRangeSpan}).";
                    return false;
                }

                for (int n = startOneBased; n <= endOneBased; n++)
                    zeroBasedIndices.Add(n - 1);
            }
        }

        return zeroBasedIndices.Count > 0;
    }

    private static bool TryParsePositiveAtomNumber(string raw, out int value)
    {
        value = 0;
        if (string.IsNullOrEmpty(raw)) return false;
        for (int i = 0; i < raw.Length; i++)
        {
            if (raw[i] < '0' || raw[i] > '9') return false;
        }
        return int.TryParse(raw, NumberStyles.None, CultureInfo.InvariantCulture, out value) &&
               value >= 1 && value <= MaxAtomHighlightIndex;
    }

    /// <summary>
    /// Formats 0-based atom indices into a compact canonical 1-based selector string (e.g., <c>@1,2,5-10</c>).
    /// Collapses runs of 3 or more consecutive indices into <c>a-b</c> ranges.
    /// </summary>
    public static string FormatAtomIndexSelector(IEnumerable<int> zeroBasedIndices)
    {
        if (zeroBasedIndices == null) return "";
        var sorted = zeroBasedIndices.Where(i => i >= 0).Distinct().OrderBy(i => i).ToList();
        if (sorted.Count == 0) return "";

        var parts = new List<string>();
        int i = 0;
        while (i < sorted.Count)
        {
            int start = sorted[i] + 1;
            int end = start;
            while (i + 1 < sorted.Count && sorted[i + 1] + 1 == end + 1)
            {
                i++;
                end = sorted[i] + 1;
            }

            if (end - start >= 2)
                parts.Add($"{start.ToString(CultureInfo.InvariantCulture)}-{end.ToString(CultureInfo.InvariantCulture)}");
            else if (end == start + 1)
            {
                parts.Add(start.ToString(CultureInfo.InvariantCulture));
                parts.Add(end.ToString(CultureInfo.InvariantCulture));
            }
            else
                parts.Add(start.ToString(CultureInfo.InvariantCulture));

            i++;
        }

        return "@" + string.Join(",", parts);
    }

    /// <summary>
    /// Parses 'key=value' style text and optional space-separated highlight queries.
    /// Throws <see cref="InvalidSmilesException"/> on any invalid token or value.
    /// </summary>
    public static RenderOptions Parse(string? styleText = null, string? highlightText = null)
    {
        if (!TryParse(styleText, highlightText, out var options, out var error))
        {
            DiagnosticLog.Warn("RenderOptions", error ?? "Invalid render options.");
            throw new InvalidSmilesException(error ?? "Invalid render options.");
        }
        return options;
    }

    public static List<string> ExtractStyleTokens(string? styleText)
    {
        var result = new List<string>();
        if (string.IsNullOrWhiteSpace(styleText)) return result;

        foreach (var token in styleText!.Split(WhitespaceSeparators, StringSplitOptions.RemoveEmptyEntries))
            result.Add(token);
        return result;
    }

    /// <summary>
    /// Keys replaced by Quick Presets (preset, theme, bg, ink, weight, spacing, margin, carbon).
    /// Non-preset tokens (label, size, rot, align, hl-color) are preserved losslessly.
    /// </summary>
    public static bool IsPresetVisualToken(string token)
    {
        int eqIdx = token.IndexOf('=');
        if (eqIdx <= 0) return false;
        var key = token.Substring(0, eqIdx).Trim().ToLowerInvariant();
        return key is "preset" or "theme" or "bg" or "ink" or "weight" or "spacing" or "margin" or "carbon";
    }

    /// <summary>
    /// Per-cell / per-shape geometric tokens preserved during multi-target Style Editor apply
    /// when "Keep per-cell rot/align/highlight" is checked.
    /// </summary>
    public static bool IsPerCellStructuralToken(string token)
    {
        int eqIdx = token.IndexOf('=');
        if (eqIdx <= 0) return false;
        var key = token.Substring(0, eqIdx).Trim().ToLowerInvariant();
        return key is "rot" or "align";
    }

    /// <summary>
    /// Merges a Quick Preset style onto an existing style string, replacing preset-owned visual keys
    /// while losslessly preserving label=, size=, rot=, align=, and hl-color=.
    /// </summary>
    public static string MergeQuickPreset(string? existingStyle, string? presetStyle)
    {
        var kept = new List<string>();
        bool targetIsExpanded = false;
        if (!string.IsNullOrWhiteSpace(presetStyle))
        {
            var presetTokens = ExtractStyleTokens(presetStyle);
            kept.AddRange(presetTokens);
            targetIsExpanded = presetTokens.Any(t => string.Equals(t, "preset=expanded", StringComparison.OrdinalIgnoreCase));
        }

        foreach (var token in ExtractStyleTokens(existingStyle))
        {
            if (IsPresetVisualToken(token))
                continue;

            int eqIdx = token.IndexOf('=');
            if (eqIdx > 0 && string.Equals(token.Substring(0, eqIdx), "label", StringComparison.OrdinalIgnoreCase))
            {
                var rawParts = token.Substring(eqIdx + 1).Split(',');
                var cleanedParts = new List<string>(rawParts.Length);
                foreach (var p in rawParts)
                {
                    var lower = p.Trim().ToLowerInvariant();
                    if (string.IsNullOrEmpty(lower)) continue;
                    // Strip stale 'none' prefix carried over from overriding preset=expanded when switching to another preset.
                    if (lower == "none")
                    {
                        cleanedParts.Clear();
                        continue;
                    }
                    // Avoid emitting redundant 'h' when target preset already unfolds hydrogens.
                    if (targetIsExpanded && lower == "h")
                        continue;
                    cleanedParts.Add(lower);
                }
                if (cleanedParts.Count > 0)
                    kept.Add("label=" + string.Join(",", cleanedParts));
                continue;
            }

            kept.Add(token);
        }

        return string.Join(" ", kept);
    }

    /// <summary>
    /// Merges a full Style Editor style onto an existing cell/shape style while preserving
    /// each target's existing rot= and align= tokens (ignoring rot=/align= from editorStyle).
    /// </summary>
    public static string MergePreservingGeometry(string? existingStyle, string? editorStyle)
    {
        var kept = new List<string>();
        var editorTokens = ExtractStyleTokens(editorStyle);
        foreach (var token in editorTokens)
        {
            if (!IsPerCellStructuralToken(token))
                kept.Add(token);
        }

        foreach (var token in ExtractStyleTokens(existingStyle))
        {
            if (IsPerCellStructuralToken(token))
                kept.Add(token);
        }

        return string.Join(" ", kept);
    }
}
