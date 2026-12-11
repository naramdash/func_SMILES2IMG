namespace Smiles2Img.Office;

/// <summary>
/// Single source of truth for the four Batch Style presets across Excel, Word, and PowerPoint.
/// Guarantees identical v2 key=value style strings, labels, and toast titles across all hosts.
/// </summary>
public readonly struct BatchStylePreset
{
    public string Style { get; }
    public string Label { get; }

    public BatchStylePreset(string style, string label)
    {
        Style = style;
        Label = label;
    }
}

public static class BatchStylePresets
{
    public const string NotificationTitle = "Batch Style";

    public static readonly BatchStylePreset ColorTrans = new("", "Standard Color (Transparent)");
    public static readonly BatchStylePreset Bw = new("theme=bw", "Publication B&W");
    public static readonly BatchStylePreset WhiteBg = new("bg=white", "White Background");
    public static readonly BatchStylePreset Dark = new("theme=dark", "Dark Mode (White Ink)");
}
