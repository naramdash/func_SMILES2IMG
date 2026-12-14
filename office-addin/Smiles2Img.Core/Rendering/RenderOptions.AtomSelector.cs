using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace Smiles2Img.Rendering;

/// <summary>
/// 1-based exact atom-index highlight selector (<c>@1-6,12</c>) parsing and canonical range formatting.
/// </summary>
public sealed partial class RenderOptions
{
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
}
