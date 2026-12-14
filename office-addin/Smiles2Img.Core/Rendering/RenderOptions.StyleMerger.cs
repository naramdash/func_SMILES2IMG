using System;
using System.Collections.Generic;
using System.Linq;

namespace Smiles2Img.Rendering;

/// <summary>
/// Token classification and lossless style merging helpers for Quick Presets and batch Style Editor updates.
/// </summary>
public sealed partial class RenderOptions
{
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
