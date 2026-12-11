using System;
using System.Collections.Generic;
using System.Globalization;

namespace Smiles2Img.Rendering;

public sealed class RenderOptions
{
    public static RenderOptions Default => new();
    public bool Color { get; set; } = true;
    public string? BaseColor { get; set; }
    public bool AtomNumbers { get; set; }
    public bool StereoLabels { get; set; }
    public bool UnfoldHydrogens { get; set; }
    public bool AllCarbons { get; set; }
    public string? Background { get; set; } = "transparent";
    public string? Transform { get; set; }
    public List<string> HighlightQueries { get; } = new();
    public string? HighlightColor { get; set; }
    public string? AlignScaffold { get; set; }
    public double? RelativeThickness { get; set; }
    public double? BondLength { get; set; }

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

    public string ToKeyString()
    {
        var parts = new List<string>(13)
        {
            Color ? "C" : "BW"
        };

        if (!string.IsNullOrWhiteSpace(BaseColor))
            parts.Add("INK-" + BaseColor!.Trim().ToLowerInvariant());
        if (AtomNumbers)
            parts.Add("NUM");
        if (StereoLabels)
            parts.Add("STR");
        if (UnfoldHydrogens)
            parts.Add("H");
        if (AllCarbons)
            parts.Add("CARB");
        if (!string.IsNullOrWhiteSpace(Background) && Background != "transparent")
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
        if (RelativeThickness.HasValue)
            parts.Add("THK-" + RelativeThickness.Value.ToString("0.##", CultureInfo.InvariantCulture));
        if (BondLength.HasValue)
            parts.Add("BL-" + BondLength.Value.ToString("0.##", CultureInfo.InvariantCulture));

        return string.Join("_", parts);
    }

    private static string ComputeHashHex(string text)
        => MoleculeRenderer.ComputeFnv1a64Hex(text);

    private static readonly char[] WhitespaceSeparators = [' ', '\t', '\r', '\n'];

    /// <summary>
    /// Strictly parses v2 space-separated 'key=value' style text and optional space-separated highlight SMARTS.
    /// Allowed style keys (9): theme, bg, ink, hl-color, label, weight, size, rot, align.
    /// Repeated keys use last-wins semantics (CSS-like), except 'label=' which accumulates as a union.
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
                    case "theme":
                        switch (valLower)
                        {
                            case "color":
                                options.Color = true;
                                options.BaseColor = null;
                                break;
                            case "bw":
                                options.Color = false;
                                options.BaseColor = null;
                                break;
                            case "dark":
                                options.Color = true;
                                options.BaseColor = "white";
                                break;
                            default:
                                errorMessage = $"Invalid theme value '{rawVal}'. Allowed: color, bw, dark.";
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

                    case "label":
                        var labelParts = rawVal.Split(',');
                        foreach (var rawPart in labelParts)
                        {
                            if (string.IsNullOrEmpty(rawPart))
                            {
                                errorMessage = $"Invalid empty entry in label value '{rawVal}'. Allowed: num, stereo, h, all-c.";
                                return false;
                            }
                            switch (rawPart.ToLowerInvariant())
                            {
                                case "num":
                                    options.AtomNumbers = true;
                                    break;
                                case "stereo":
                                    options.StereoLabels = true;
                                    break;
                                case "h":
                                    options.UnfoldHydrogens = true;
                                    break;
                                case "all-c":
                                    options.AllCarbons = true;
                                    break;
                                default:
                                    errorMessage = $"Invalid label value '{rawPart}'. Allowed: num, stereo, h, all-c.";
                                    return false;
                            }
                        }
                        break;

                    case "weight":
                        switch (valLower)
                        {
                            case "thin":
                                options.RelativeThickness = 1.0;
                                break;
                            case "normal":
                                options.RelativeThickness = null;
                                break;
                            case "bold":
                                options.RelativeThickness = 2.2;
                                break;
                            default:
                                errorMessage = $"Invalid weight value '{rawVal}'. Allowed: thin, normal, bold.";
                                return false;
                        }
                        break;

                    case "size":
                        switch (valLower)
                        {
                            case "compact":
                                options.BondLength = 48.0;
                                break;
                            case "normal":
                                options.BondLength = null;
                                break;
                            case "hd":
                                options.BondLength = 120.0;
                                break;
                            default:
                                errorMessage = $"Invalid size value '{rawVal}'. Allowed: compact, normal, hd.";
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
                        errorMessage = $"Unknown style key '{key}'. Allowed keys: theme, bg, ink, hl-color, label, weight, size, rot, align.";
                        return false;
                }
            }
        }

        if (!string.IsNullOrWhiteSpace(highlightText))
        {
            foreach (var query in highlightText!.Split(WhitespaceSeparators, StringSplitOptions.RemoveEmptyEntries))
                options.AddHighlightQuery(query);
        }

        return true;
    }

    /// <summary>
    /// Parses v2 'key=value' style text and optional space-separated highlight queries.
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

    internal static List<string> ExtractStyleTokens(string? styleText)
    {
        var result = new List<string>();
        if (string.IsNullOrWhiteSpace(styleText)) return result;

        foreach (var token in styleText!.Split(WhitespaceSeparators, StringSplitOptions.RemoveEmptyEntries))
            result.Add(token);
        return result;
    }

    internal static bool IsThemeOrColorToken(string token)
    {
        int eqIdx = token.IndexOf('=');
        if (eqIdx <= 0) return false;
        var key = token.Substring(0, eqIdx).Trim().ToLowerInvariant();
        return key is "theme" or "bg" or "ink";
    }
}
