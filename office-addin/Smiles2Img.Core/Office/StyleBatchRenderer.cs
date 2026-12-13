using System;
using System.Collections.Generic;
using Smiles2Img.Rendering;

namespace Smiles2Img.Office;

/// <summary>
/// Mutually exclusive merge policies for applying Style Presets or Style Editor changes to existing 2D structures.
/// </summary>
public enum StyleMergeMode
{
    /// <summary>One-click ribbon preset: updates preset visual tokens while preserving per-item labels, geometry, and highlight.</summary>
    QuickPreset = 0,
    /// <summary>Multi-item Style Editor: unifies visual/label/size/hl-color settings while preserving per-item rot=, align=, and highlight.</summary>
    PreservePerItemGeometry = 1,
    /// <summary>Single-item or explicit override Style Editor: replaces both style and highlight verbatim.</summary>
    OverwriteAll = 2
}

public readonly struct StyleBatchRenderResult
{
    public byte[] PngBytes { get; }
    public string? Ket { get; }
    public string? Smiles { get; }
    public string MinimalStyle { get; }
    public string? EffectiveHighlight { get; }

    public StyleBatchRenderResult(
        byte[] pngBytes,
        string? ket,
        string? smiles,
        string minimalStyle,
        string? effectiveHighlight)
    {
        PngBytes = pngBytes;
        Ket = ket;
        Smiles = smiles;
        MinimalStyle = minimalStyle;
        EffectiveHighlight = effectiveHighlight;
    }
}

/// <summary>
/// Shared per-batch style merge and deduplicated PNG render cache used by Excel, Word, and PowerPoint
/// when applying Style Presets or Style Editor changes across one or more embedded 2D shapes.
/// </summary>
public sealed class StyleBatchRenderer
{
    private readonly string _targetStyle;
    private readonly string? _highlightOverride;
    private readonly StyleMergeMode _mergeMode;
    private readonly Dictionary<string, (byte[] Png, string? Ket, string? Smiles)> _cache = new(StringComparer.Ordinal);

    public StyleBatchRenderer(
        string? targetStyle,
        string? highlightOverride,
        StyleMergeMode mergeMode)
    {
        _targetStyle = (targetStyle ?? "").Trim();
        _highlightOverride = string.IsNullOrWhiteSpace(highlightOverride) ? null : highlightOverride!.Trim();
        _mergeMode = mergeMode;
    }

    public (string MinimalStyle, string? EffectiveHighlight, RenderOptions Options) ResolveItemStyle(
        string? existingStyle,
        string? existingHighlight)
    {
        string effStyle;
        string? effHl;
        switch (_mergeMode)
        {
            case StyleMergeMode.QuickPreset:
                effStyle = RenderOptions.MergeQuickPreset(existingStyle, _targetStyle);
                effHl = existingHighlight;
                break;
            case StyleMergeMode.PreservePerItemGeometry:
                effStyle = RenderOptions.MergePreservingGeometry(existingStyle, _targetStyle);
                effHl = existingHighlight;
                break;
            default:
                effStyle = _targetStyle;
                effHl = _highlightOverride;
                break;
        }

        var opts = RenderOptions.Parse(effStyle, effHl);
        return (opts.ToMinimalStyleString(), effHl, opts);
    }

    public bool TryRender(
        string rawStructure,
        string? existingStyle,
        string? existingHighlight,
        out StyleBatchRenderResult result)
    {
        var (minimalStyle, effHl, opts) = ResolveItemStyle(existingStyle, existingHighlight);
        var cacheKey = rawStructure + "\u001f" + minimalStyle + "\u001f" + (effHl ?? "");
        if (!_cache.TryGetValue(cacheKey, out var rendered))
        {
            if (!MoleculeRenderer.TryRenderStructure(rawStructure, opts, out var pngBytes, out var ket, out var smiles) ||
                pngBytes == null)
            {
                result = default;
                return false;
            }
            rendered = (pngBytes, ket, smiles);
            _cache[cacheKey] = rendered;
        }

        result = new StyleBatchRenderResult(rendered.Png, rendered.Ket, rendered.Smiles, minimalStyle, effHl);
        return true;
    }
}
