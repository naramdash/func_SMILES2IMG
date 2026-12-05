namespace Smiles2Img.Office;

/// <summary>
/// Single source of truth for the four Batch Style presets across Excel, Word, and PowerPoint.
/// Guarantees identical background tokens, style tokens, labels, and toast titles across all hosts.
/// </summary>
public readonly struct BatchStylePreset
{
    public string Background { get; }
    public string Style { get; }
    public string Label { get; }

    public BatchStylePreset(string background, string style, string label)
    {
        Background = background;
        Style = style;
        Label = label;
    }
}

public static class BatchStylePresets
{
    public const string NotificationTitle = "Batch Style";

    public static readonly BatchStylePreset ColorTrans = new("trans", "color", "Standard Color (Transparent)");
    public static readonly BatchStylePreset Bw = new("trans", "bw", "Publication B&W");
    public static readonly BatchStylePreset WhiteBg = new("white", "color", "White Background");
    public static readonly BatchStylePreset Dark = new("trans", "white", "Dark Mode (White Ink)");
}
