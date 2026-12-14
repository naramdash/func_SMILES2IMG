namespace Smiles2Img.Office;

/// <summary>
/// Single source of truth for the nine quick Style Presets across Excel, Word, and PowerPoint.
/// Guarantees identical preset= style strings, menu labels, and toast titles across all hosts.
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
}

public static class StylePresets
{
    public const string NotificationTitle = "Style Presets";

    public static readonly StylePreset StandardColor = new("", "Standard Color");
    public static readonly StylePreset Acs = new("preset=acs", "ACS Journal (1996 B&W)");
    public static readonly StylePreset AcsColor = new("preset=acs-color", "ACS Journal (1996 Color)");
    public static readonly StylePreset Patent = new("preset=patent", "Patent (Bold B&W)");
    public static readonly StylePreset Textbook = new("preset=textbook", "Textbook (All-C Color)");
    public static readonly StylePreset Expanded = new("preset=expanded", "Exam / Expanded (Full H B&W)");
    public static readonly StylePreset Slide = new("preset=slide", "Presentation (Bold Color)");
    public static readonly StylePreset DarkMono = new("preset=dark-mono", "Dark Slide (Pure White)");
    public static readonly StylePreset Dark = new("preset=dark", "Dark Slide (Pastel Color)");
}
