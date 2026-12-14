using System;
using System.Runtime.CompilerServices;
using ExcelDna.Integration;
using ExcelDna.Logging;
using Smiles2Img.Excel.Images;

[assembly: InternalsVisibleTo("Smiles2Img.Tests")]

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    internal const string ArgSmilesImgDesc = "Strict SMILES or reaction SMILES (>>) string/cell (e.g., A2, \"CCO\"). #VALUE! if not SMILES or on invalid syntax.";
    internal const string ArgNameDesc = "Compound name, IUPAC name, or CAS number (e.g., \"Aspirin\", \"50-78-2\"). #N/A if unknown or offline.";
    internal const string ArgStyleDesc = "Optional key=value style: preset=acs|acs-color|wiley|patent|textbook|expanded|slide|dark|dark-mono, theme=, bg=, ink=, hl-color=, weight=, size=, spacing=, margin=, carbon=skeletal|methyl|all, label=stereo,num,h,abs, rot=, align=. #VALUE! on error.";
    internal const string ArgHighlightDesc = "Optional SMARTS/SMILES query, 1-based @atoms (@1-6,12), or cell ref (space-separated union). Color uses hl-color= in [style]. #VALUE! on bad syntax.";
    internal const string ArgSmilesScalarDesc = "Strict SMILES string/cell. #VALUE! if not SMILES (e.g. InChI/KET/CDXML); #N/A on queries (*), reactions (>>), or invalid SMILES.";
    internal const string ArgInchiScalarDesc = "Strict IUPAC InChI string/cell (\"InChI=1S/...\"). #VALUE! if not InChI; #N/A if unparseable.";
    internal const string ArgCasScalarDesc = "Strict CAS Registry Number string/cell (e.g., \"50-78-2\"). #VALUE! on invalid format/check digit; #N/A if offline/unknown.";
    internal const string ArgTpsaIncludeSpDesc = "Optional BOOL (TRUE/FALSE or 1/0): FALSE (default, Ertl N/O only = RDKit) or TRUE (include S & P = PubChem). #VALUE! on text/other values.";
    internal const string ArgSmartsQueryDesc = "Substructure query in SMILES or SMARTS (e.g., \"c1ccccc1\", \"[CX3](=O)[OX2H1]\"). #VALUE! on bad syntax.";

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Show diagnostics")]
    public static void ShowDiagnostics() => LogDisplay.Show();
}

public static partial class FloatFunctions
{
    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Refit floating images")]
    public static void RefitFloatingImages()
    {
        try { FloatingPictures.RefitActiveSheet(); }
        catch (Exception error) { LogDisplay.WriteLine("SMILES2IMG.FLOAT refit: " + error.Message); }
    }
}
