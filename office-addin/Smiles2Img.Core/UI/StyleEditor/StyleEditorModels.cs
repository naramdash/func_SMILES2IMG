using System.Collections.Generic;

namespace Smiles2Img.UI;

public sealed class StyleEditorRequest
{
    public string HostApp { get; set; } = "Excel";
    public string? PreviewStructure { get; set; }
    public string? InitialStyle { get; set; }
    public string? InitialHighlight { get; set; }
    public bool HasSelection { get; set; } = true;
    public bool IsMultiSelection { get; set; }
    public string SelectionScopeLabel { get; set; } = "Selected structure(s)";
    public string AllScopeLabel { get; set; } = "Entire active sheet";
    public bool DefaultApplyToAll { get; set; }
}

public sealed class StyleEditorResult
{
    public string Style { get; set; } = "";
    public string Highlight { get; set; } = "";
    public bool HighlightModified { get; set; }
    public bool ApplyToAll { get; set; }
    public bool PreservePerItemGeometry { get; set; }
}

public sealed class StructureQueryPreset
{
    public string Category { get; }
    public string Label { get; }
    public string Query { get; }

    public StructureQueryPreset(string category, string label, string query)
    {
        Category = category;
        Label = label;
        Query = query;
    }
}

internal enum PreviewBackdrop
{
    Checkerboard = 0,
    White = 1,
    DarkNavy = 2
}

public enum HighlightPickMode
{
    /// <summary>Highlights ONLY the exact clicked/dragged atoms &amp; connecting bonds via 1-based @indices (e.g., @5-10).</summary>
    ExactAtoms = 0,
    /// <summary>Extracts a chemical SMILES/SMARTS substructure pattern matching all identical groups across molecules.</summary>
    SubstructureSmarts = 1
}

internal enum CanvasSelectionOp
{
    Replace = 0,
    Add = 1,
    Remove = 2
}

public sealed partial class StyleEditorDialog
{
    public const string DefaultPreviewSampleSmiles = "CC(C)Cc1ccc(cc1)[C@H](C)C(=O)O"; // (S)-Ibuprofen

    /// <summary>
    /// Curated, Indigo 1.49.0-verified medicinal &amp; organic chemistry motifs for 1-click substructure highlighting.
    /// </summary>
    public static readonly IReadOnlyList<StructureQueryPreset> HighlightMotifs =
    [
        new("Aromatic & Rings", "Benzene / Phenyl ring", "c1ccccc1"),
        new("Aromatic & Rings", "Pyridine ring", "c1ccncc1"),
        new("Aromatic & Rings", "Indole core", "c1ccc2[nH]ccc2c1"),
        new("Aromatic & Rings", "Any aromatic atom", "[a]"),
        new("Aromatic & Rings", "Ring heteroatom (N/O/S)", "[!#6;r]"),

        new("Oxygen & Carbonyl", "Carboxylic acid (-COOH)", "[CX3](=O)[OX2H1]"),
        new("Oxygen & Carbonyl", "Ester (-COOR)", "[CX3](=O)[OX2H0][#6]"),
        new("Oxygen & Carbonyl", "Carbonyl (C=O)", "[CX3]=O"),
        new("Oxygen & Carbonyl", "Hydroxyl / Alcohol (-OH)", "[OX2H]"),

        new("Nitrogen & Sulfur", "Amide (-CONH- / -CONR2)", "[CX3](=O)[NX3]"),
        new("Nitrogen & Sulfur", "Amine (non-amide N)", "[NX3;!$(NC=O)]"),
        new("Nitrogen & Sulfur", "Nitro (-NO2)", "[$([NX3](=O)=O),$([NX3+](=O)[O-])](~[O])~[O]"),
        new("Nitrogen & Sulfur", "Nitrile (-C#N)", "C#N"),
        new("Nitrogen & Sulfur", "Sulfonamide (-SO2N-)", "[SX4](=O)(=O)[NX3]"),

        new("Halogens", "Any Halogen (F, Cl, Br, I)", "[F,Cl,Br,I]"),
        new("Halogens", "Trifluoromethyl (-CF3)", "C(F)(F)F"),
        new("Halogens", "Fluorine (-F)", "[F]")
    ];

    /// <summary>
    /// Curated, Indigo 1.49.0-verified common ring templates for 1-click 2D scaffold alignment (<c>align=</c>).
    /// </summary>
    public static readonly IReadOnlyList<StructureQueryPreset> AlignmentScaffolds =
    [
        new("Common Cores", "Benzene ring", "c1ccccc1"),
        new("Common Cores", "Cyclohexane ring", "C1CCCCC1"),
        new("Common Cores", "Naphthalene", "c1ccc2ccccc2c1"),
        new("Common Cores", "Pyridine ring", "c1ccncc1"),
        new("Common Cores", "Indole core", "c1ccc2[nH]ccc2c1"),
        new("Common Cores", "Quinoline core", "c1ccc2ncccc2c1"),
        new("Common Cores", "Purine core", "c1ncc2[nH]cnc2n1"),
        new("Common Cores", "Piperazine ring", "C1CNCCN1")
    ];
}
