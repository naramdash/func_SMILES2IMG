using Smiles2Img.Rendering;

namespace Smiles2Img.Office;

/// <summary>
/// Single source of truth facade for the nine quick Style Presets across Excel, Word, and PowerPoint.
/// Backed by <see cref="StylePresetRegistry"/> so preset= tokens, labels, and tooltips stay identical across hosts.
/// </summary>
public readonly struct StylePreset
{
    public string Style { get; }
    public string Label { get; }

    public StylePreset(string style, string label)
    {
        Style = style;
        Label = label;
    }

    internal static StylePreset FromRegistry(StylePresetId id)
    {
        var def = StylePresetRegistry.Get(id);
        return new StylePreset(def.StyleString, def.MenuLabel);
    }
}

public static class StylePresets
{
    public const string NotificationTitle = "Style Presets";

    public static readonly StylePreset StandardColor = StylePreset.FromRegistry(StylePresetId.Default);
    public static readonly StylePreset Acs = StylePreset.FromRegistry(StylePresetId.Acs);
    public static readonly StylePreset AcsColor = StylePreset.FromRegistry(StylePresetId.AcsColor);
    public static readonly StylePreset Patent = StylePreset.FromRegistry(StylePresetId.Patent);
    public static readonly StylePreset Textbook = StylePreset.FromRegistry(StylePresetId.Textbook);
    public static readonly StylePreset Expanded = StylePreset.FromRegistry(StylePresetId.Expanded);
    public static readonly StylePreset Slide = StylePreset.FromRegistry(StylePresetId.Slide);
    public static readonly StylePreset DarkMono = StylePreset.FromRegistry(StylePresetId.DarkMono);
    public static readonly StylePreset Dark = StylePreset.FromRegistry(StylePresetId.Dark);
}
