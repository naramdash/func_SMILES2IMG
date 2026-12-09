using System;
using System.Collections.Generic;
using System.Diagnostics;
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
            parts.Add("HL-" + ComputeShortSha1Hex(HighlightQueries[0]));
        else if (HighlightQueries.Count > 1)
            parts.Add("HL-" + ComputeShortSha1Hex(string.Join("\n", HighlightQueries)));
        if (!string.IsNullOrWhiteSpace(HighlightColor))
            parts.Add("HLC-" + HighlightColor!.Trim().ToLowerInvariant());
        if (!string.IsNullOrWhiteSpace(AlignScaffold))
            parts.Add("ALN-" + ComputeShortSha1Hex(AlignScaffold!.Trim()));
        if (RelativeThickness.HasValue)
            parts.Add("THK-" + RelativeThickness.Value.ToString("0.##", CultureInfo.InvariantCulture));
        if (BondLength.HasValue)
            parts.Add("BL-" + BondLength.Value.ToString("0.##", CultureInfo.InvariantCulture));

        return string.Join("_", parts);
    }

    private static string ComputeShortSha1Hex(string text)
        => MoleculeRenderer.ComputeFnv1a64Hex(text);

    private static readonly char[] PrimaryStyleSeparators = [' ', ',', '|', ';'];
    private static readonly char[] SecondaryStyleSeparators = ['+', '/'];
    private static readonly char[] TransformSeparators = [' ', ',', '|', ';'];

    /// <summary>
    /// Parses Excel formula arguments into validated RenderOptions.
    /// Supports legacy booleans/numbers and modern string tokens.
    /// </summary>
    public static RenderOptions Parse(object? bgArg, object? styleArg, object? transformArg)
    {
        var options = new RenderOptions();

        // 1. Background (2nd argument)
        if (bgArg is bool bgBool)
        {
            options.Color = bgBool;
            options.Background = "transparent";
        }
        else if (bgArg is double bgNum)
        {
            options.Color = bgNum != 0;
            options.Background = "transparent";
        }
        else if (bgArg is string bgStr && !string.IsNullOrWhiteSpace(bgStr))
        {
            var raw = bgStr.Trim().ToLowerInvariant();
            if (raw is "false" or "bw" or "mono")
            {
                options.Color = false;
                options.Background = "transparent";
            }
            else
            {
                options.Background = ColorHelper.Normalize(raw, isBackground: true);
            }
        }

        // 2. Style / Domain options (3rd argument)
        var extraTransforms = new List<string>();
        if (styleArg is bool sBool)
        {
            options.Color = sBool;
        }
        else if (styleArg is double d)
        {
            options.Color = d != 0;
        }
        else if (styleArg is string sStr && !string.IsNullOrWhiteSpace(sStr))
        {
            foreach (var rawToken in ExtractStyleTokens(sStr))
            {
                if (TryExtractHighlightQuery(rawToken, out var hlQuery, out var hlColor))
                {
                    options.AddHighlightQuery(hlQuery);
                    if (!string.IsNullOrWhiteSpace(hlColor))
                        options.HighlightColor = hlColor;
                    continue;
                }

                if (TryExtractAlignScaffold(rawToken, out var alignScaffold))
                {
                    options.AlignScaffold = alignScaffold;
                    continue;
                }

                var token = rawToken.ToLowerInvariant();
                switch (token)
                {
                    case "bw" or "mono" or "monochrome" or "black" or "gray" or "grayscale" or "false":
                        options.Color = false;
                        break;
                    case "color" or "colour" or "cpk" or "true":
                        options.Color = true;
                        break;
                    case "white" or "light":
                        options.BaseColor = "white";
                        break;
                    case "num" or "number" or "numbers" or "idx" or "index" or "atom-num" or "atom-nums" or "atom-ids" or "atom-number":
                        options.AtomNumbers = true;
                        break;
                    case "stereo" or "chiral" or "abs" or "ext" or "stereochemistry":
                        options.StereoLabels = true;
                        break;
                    case "h" or "hydrogen" or "hydrogens" or "unfoldh" or "all-h":
                        options.UnfoldHydrogens = true;
                        break;
                    case "carbon" or "carbons" or "all-c" or "c":
                        options.AllCarbons = true;
                        break;
                    case "thin":
                        options.RelativeThickness = 1.0;
                        break;
                    case "bold" or "thick":
                        options.RelativeThickness = 2.2;
                        break;
                    case "hd" or "highres" or "print" or "dpi=300":
                        options.BondLength = 120.0;
                        break;
                    case "compact":
                        options.BondLength = 48.0;
                        break;
                    case "flip" or "flipx" or "flipy":
                        // Mirror reflection is disabled for stereochemical reliability; silently ignored for legacy workbook compatibility.
                        break;
                    default:
                        if (TryParseRotationToken(token, out var rotToken))
                        {
                            extraTransforms.Add(rotToken);
                        }
                        else if (token.StartsWith("ink=", StringComparison.Ordinal) ||
                            token.StartsWith("line=", StringComparison.Ordinal) ||
                            token.StartsWith("base=", StringComparison.Ordinal))
                        {
                            options.BaseColor = ColorHelper.Normalize(token);
                        }
                        else if (TryExtractNamedColorArg(token, out var namedHlColor))
                        {
                            options.HighlightColor = namedHlColor;
                        }
                        else if (TryParseClampedDoubleArg(token, ["thickness="], 0.5, 4.0, out var thk))
                        {
                            options.RelativeThickness = thk;
                        }
                        else if (TryParseClampedDoubleArg(token, ["bond=", "bond-length="], 24.0, 200.0, out var bl))
                        {
                            options.BondLength = bl;
                        }
                        else
                        {
                            DiagnosticLog.Warn("RenderOptions", $"Unrecognized style token ignored: '{rawToken}'");
                        }
                        break;
                }
            }
        }

        // 3. Transform (4th argument)
        var transforms = new List<string>(extraTransforms);
        if (transformArg is string transStr && !string.IsNullOrWhiteSpace(transStr))
        {
            foreach (var rawPart in SplitRespectingBrackets(transStr, TransformSeparators))
            {
                var part = rawPart.Trim();
                if (TryExtractAlignScaffold(part, out var alignScaffold))
                {
                    options.AlignScaffold = alignScaffold;
                    continue;
                }

                var t = part.ToLowerInvariant();
                if (TryParseRotationToken(t, out var rotToken))
                    transforms.Add(rotToken);
                else if (t is not ("flip" or "flipx" or "flipy"))
                    DiagnosticLog.Warn("RenderOptions", $"Unrecognized transform token ignored: '{part}'");
            }
        }

        if (transforms.Count > 0)
            options.Transform = string.Join(",", transforms);

        return options;
    }

    private static readonly string[] HighlightPrefixes = ["highlight:", "highlight=", "hl:", "hl="];
    private static readonly string[] AlignPrefixes = ["align:", "align="];

    internal static bool TryParseRotationToken(string token, out string normalized)
    {
        normalized = "";
        if (string.IsNullOrEmpty(token) || !token.StartsWith("rot", StringComparison.OrdinalIgnoreCase))
            return false;

        var lower = token.ToLowerInvariant();
        if (lower is "rot90" or "rot180" or "rot270")
        {
            normalized = lower;
            return true;
        }

        var numPart = lower.Substring(3);
        if (numPart.Length == 0) return false;
        if (!double.TryParse(numPart, NumberStyles.Float, CultureInfo.InvariantCulture, out var deg))
            return false;
        if (double.IsNaN(deg) || double.IsInfinity(deg) || Math.Abs(deg) > 3600.0)
            return false;

        normalized = "rot" + deg.ToString("0.##", CultureInfo.InvariantCulture);
        return true;
    }

    private static bool TryExtractNamedColorArg(string lowerToken, out string normalizedColor)
    {
        normalizedColor = "";
        string? rawColor = null;
        if (lowerToken.StartsWith("hl-color=", StringComparison.Ordinal))
            rawColor = lowerToken.Substring("hl-color=".Length);
        else if (lowerToken.StartsWith("highlight-color=", StringComparison.Ordinal))
            rawColor = lowerToken.Substring("highlight-color=".Length);
        else if (lowerToken.StartsWith("hlcolor=", StringComparison.Ordinal))
            rawColor = lowerToken.Substring("hlcolor=".Length);

        if (string.IsNullOrWhiteSpace(rawColor)) return false;
        var norm = ColorHelper.Normalize(rawColor);
        if (!string.IsNullOrWhiteSpace(norm) && ColorHelper.TryGetRgb(norm, out _, out _, out _))
        {
            normalizedColor = norm!;
            return true;
        }
        return false;
    }

    private static bool TryParseClampedDoubleArg(string lowerToken, string[] prefixes, double min, double max, out double value)
    {
        value = 0;
        foreach (var prefix in prefixes)
        {
            if (lowerToken.StartsWith(prefix, StringComparison.Ordinal))
            {
                var raw = lowerToken.Substring(prefix.Length).Trim();
                if (double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out var parsed) &&
                    !double.IsNaN(parsed) && !double.IsInfinity(parsed))
                {
                    value = Math.Max(min, Math.Min(max, parsed));
                    return true;
                }
            }
        }
        return false;
    }

    internal static List<string> ExtractStyleTokens(string? styleText)
    {
        var result = new List<string>();
        if (string.IsNullOrWhiteSpace(styleText)) return result;

        var primaryTokens = SplitRespectingBrackets(styleText!, PrimaryStyleSeparators);
        foreach (var primaryRaw in primaryTokens)
        {
            var trimmedPrimary = primaryRaw.Trim();
            if (TryExtractHighlightQuery(trimmedPrimary, out _, out _) ||
                TryExtractAlignScaffold(trimmedPrimary, out _))
            {
                result.Add(trimmedPrimary);
                continue;
            }

            var subTokens = SplitRespectingBrackets(trimmedPrimary, SecondaryStyleSeparators, stopAtSpecialPrefix: true);
            foreach (var rawToken in subTokens)
            {
                var trimmed = rawToken.Trim();
                if (!string.IsNullOrEmpty(trimmed))
                    result.Add(trimmed);
            }
        }
        return result;
    }

    internal static bool IsColorOrInkToken(string token)
    {
        var lower = token.Trim().ToLowerInvariant();
        return lower is "bw" or "mono" or "monochrome" or "black" or "gray" or "grayscale" or "false"
            or "color" or "colour" or "cpk" or "true"
            or "white" or "light"
            || lower.StartsWith("ink=", StringComparison.Ordinal)
            || lower.StartsWith("line=", StringComparison.Ordinal)
            || lower.StartsWith("base=", StringComparison.Ordinal);
    }

    private static bool StartsWithSpecialPrefix(string token)
    {
        if (token.StartsWith("hl(", StringComparison.OrdinalIgnoreCase) ||
            token.StartsWith("highlight(", StringComparison.OrdinalIgnoreCase))
            return true;

        foreach (var prefix in HighlightPrefixes)
        {
            if (token.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                return true;
        }
        foreach (var prefix in AlignPrefixes)
        {
            if (token.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                return true;
        }
        return false;
    }

    private static List<string> SplitRespectingBrackets(string input, char[] separators, bool stopAtSpecialPrefix = false)
    {
        var tokens = new List<string>();
        var start = 0;
        var depth = 0;
        for (var i = 0; i < input.Length; i++)
        {
            var ch = input[i];
            if (ch == '[') depth++;
            else if (ch == ']' && depth > 0) depth--;
            else if (depth == 0 && Array.IndexOf(separators, ch) >= 0)
            {
                var seg = input.Substring(start, i - start).Trim();
                if (!string.IsNullOrEmpty(seg))
                    tokens.Add(seg);
                start = i + 1;
                if (stopAtSpecialPrefix && StartsWithSpecialPrefix(input.Substring(start).TrimStart()))
                    break;
            }
        }
        var tail = input.Substring(start).Trim();
        if (!string.IsNullOrEmpty(tail))
            tokens.Add(tail);
        return tokens;
    }

    private static bool TryExtractAlignScaffold(string token, out string scaffold)
    {
        scaffold = "";
        foreach (var prefix in AlignPrefixes)
        {
            if (token.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
            {
                var extracted = token.Substring(prefix.Length).Trim();
                if (!string.IsNullOrEmpty(extracted))
                {
                    scaffold = extracted;
                    return true;
                }
            }
        }
        return false;
    }

    private static bool TryExtractHighlightQuery(string token, out string query, out string? color)
    {
        query = "";
        color = null;

        // Support colored highlight syntax: hl(#2563EB):<SMARTS> or highlight(blue)=<SMARTS>
        int openParen = -1;
        if (token.StartsWith("hl(", StringComparison.OrdinalIgnoreCase))
            openParen = 2;
        else if (token.StartsWith("highlight(", StringComparison.OrdinalIgnoreCase))
            openParen = 9;

        if (openParen >= 0)
        {
            int closeParen = token.IndexOf(')', openParen + 1);
            if (closeParen > openParen + 1 &&
                closeParen + 1 < token.Length &&
                (token[closeParen + 1] == ':' || token[closeParen + 1] == '='))
            {
                var rawColor = token.Substring(openParen + 1, closeParen - openParen - 1).Trim();
                var extracted = token.Substring(closeParen + 2).Trim();
                if (!string.IsNullOrEmpty(extracted))
                {
                    var normColor = ColorHelper.Normalize(rawColor);
                    if (ColorHelper.TryGetRgb(normColor, out _, out _, out _))
                        color = normColor;
                    query = extracted;
                    return true;
                }
            }
        }

        foreach (var prefix in HighlightPrefixes)
        {
            if (token.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
            {
                var extracted = token.Substring(prefix.Length).Trim();
                if (!string.IsNullOrEmpty(extracted))
                {
                    query = extracted;
                    return true;
                }
            }
        }
        return false;
    }
}
