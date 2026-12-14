using System;
using System.Collections.Generic;
using System.Globalization;

namespace Smiles2Img.Rendering;

/// <summary>
/// Strict v2.1 key=value parsing, cache-key serialization, and minimal canonical style string formatting.
/// </summary>
public sealed partial class RenderOptions
{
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

    private static string NormalizeInkForKey(ColorTheme theme, string? baseColor)
    {
        var defaultInk = theme is ColorTheme.Dark or ColorTheme.DarkMono ? "white" : "black";
        var actual = CanonicalInk(baseColor);
        return string.Equals(actual, defaultInk, StringComparison.OrdinalIgnoreCase) ? "" : actual;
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
}
