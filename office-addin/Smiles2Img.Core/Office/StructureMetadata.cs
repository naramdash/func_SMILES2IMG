using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Smiles2Img.Rendering;

namespace Smiles2Img.Office;

/// <summary>
/// Pure text metadata serializer and extractor for Office shape AlternativeText / Title tags
/// (KET:, SMILES:, MOLSTAR:, STYLE:, HL:) across Word, PowerPoint, and Excel.
/// </summary>
public static class StructureMetadata
{
    public const string KetPrefix = "KET:";
    public const string SmilesPrefix = "SMILES:";
    public const string MolstarPrefix = "MOLSTAR:";
    public const string StylePrefix = "STYLE:";
    public const string HighlightPrefix = "HL:";

    private static readonly Regex SmilesTagRegex = new(
        @"(?:^|\b|\s)SMILES:\s*(?<smiles>[^\r\n]+)",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex StyleTagRegex = new(
        @"(?:^|[\r\n])\s*STYLE:\s*(?<style>[^\r\n]+)",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex HighlightTagRegex = new(
        @"(?:^|[\r\n])\s*HL:\s*(?<hl>[^\r\n]+)",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    public static bool IsMolstar(params string?[] texts)
    {
        foreach (var text in texts)
        {
            if (string.IsNullOrWhiteSpace(text)) continue;
            if (text!.IndexOf(MolstarPrefix, StringComparison.OrdinalIgnoreCase) >= 0)
                return true;
        }
        return false;
    }

    public static string FormatAlternativeText(string? ket, string? smiles)
    {
        if (!string.IsNullOrEmpty(ket))
            return KetPrefix + ket;
        return SmilesPrefix + (smiles ?? "");
    }

    public static string FormatTitle(string? smiles, string defaultTitle = "Molecule")
        => FormatTitleWithStyle(smiles, style: null, highlight: null, defaultTitle: defaultTitle);

    public static string FormatTitleWithStyle(string? smiles, string? style, string? highlight = null, string defaultTitle = "Molecule")
    {
        var trimmedSmiles = smiles?.Trim() ?? "";
        var trimmedStyle = style?.Trim() ?? "";
        var trimmedHighlight = highlight?.Trim() ?? "";

        if (string.IsNullOrEmpty(trimmedStyle) && string.IsNullOrEmpty(trimmedHighlight))
            return !string.IsNullOrEmpty(trimmedSmiles) ? SmilesPrefix + trimmedSmiles : defaultTitle;

        var lines = new List<string>(3);
        if (!string.IsNullOrEmpty(trimmedSmiles))
            lines.Add(SmilesPrefix + trimmedSmiles);
        if (!string.IsNullOrEmpty(trimmedStyle))
            lines.Add(StylePrefix + trimmedStyle);
        if (!string.IsNullOrEmpty(trimmedHighlight))
            lines.Add(HighlightPrefix + trimmedHighlight);
        return string.Join("\n", lines);
    }

    public static string? ExtractStyle(params string?[] texts)
    {
        foreach (var text in texts)
        {
            if (string.IsNullOrWhiteSpace(text)) continue;
            var match = StyleTagRegex.Match(text!);
            if (match.Success)
            {
                var val = match.Groups["style"].Value.Trim();
                if (!string.IsNullOrEmpty(val))
                    return val;
            }
        }
        return null;
    }

    public static string? ExtractHighlight(params string?[] texts)
    {
        foreach (var text in texts)
        {
            if (string.IsNullOrWhiteSpace(text)) continue;
            var match = HighlightTagRegex.Match(text!);
            if (match.Success)
            {
                var val = match.Groups["hl"].Value.Trim();
                if (!string.IsNullOrEmpty(val))
                    return val;
            }
        }
        return null;
    }

    public static string? ExtractStructure(params string?[] texts)
    {
        foreach (var text in texts)
        {
            if (string.IsNullOrWhiteSpace(text)) continue;
            var trimmed = text!.Trim();

            if (trimmed.StartsWith(KetPrefix, StringComparison.OrdinalIgnoreCase))
                return StripTrailingSmilesTag(trimmed.Substring(KetPrefix.Length).Trim());

            var ketIdx = trimmed.IndexOf(KetPrefix, StringComparison.OrdinalIgnoreCase);
            if (ketIdx >= 0)
                return StripTrailingSmilesTag(trimmed.Substring(ketIdx + KetPrefix.Length).Trim());
        }

        return ExtractSmiles(texts);
    }

    public static string? ExtractSmiles(params string?[] texts)
    {
        foreach (var text in texts)
        {
            if (string.IsNullOrWhiteSpace(text)) continue;
            var trimmed = text!.Trim();

            if (trimmed.StartsWith(SmilesPrefix, StringComparison.OrdinalIgnoreCase))
            {
                var rest = trimmed.Substring(SmilesPrefix.Length);
                int nl = rest.IndexOfAny(['\r', '\n']);
                if (nl >= 0) rest = rest.Substring(0, nl);
                return rest.Trim();
            }

            var match = SmilesTagRegex.Match(trimmed);
            if (match.Success)
                return match.Groups["smiles"].Value.Trim();
        }

        foreach (var text in texts)
        {
            if (string.IsNullOrWhiteSpace(text)) continue;
            var trimmed = text!.Trim();
            if (MoleculeRenderer.IsKet(trimmed))
            {
                var converted = StructureConverter.TryConvertToSmiles(trimmed);
                if (!string.IsNullOrEmpty(converted))
                    return converted;
            }
            if (MoleculeRenderer.IsInchi(trimmed))
            {
                var converted = StructureConverter.TryConvertToSmiles(trimmed);
                if (!string.IsNullOrEmpty(converted))
                    return converted;
                return MoleculeRenderer.NormalizeInchi(trimmed);
            }
        }

        return null;
    }

    public static string CompactKet(string? ket) => StructureConverter.CompactKet(ket);

    private static string StripTrailingSmilesTag(string ketText)
    {
        var smilesIdx = ketText.IndexOf("\nSMILES:", StringComparison.OrdinalIgnoreCase);
        if (smilesIdx >= 0)
            return ketText.Substring(0, smilesIdx).Trim();
        return ketText;
    }
}
