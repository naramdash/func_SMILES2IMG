using ExcelDna.Integration;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "SMILES2IMG", Category = "SMILES",
        Description = "[Excel 365/2024+] In-cell 2D image (offline Indigo) for strict SMILES or >> reactions, key=value [style], SMARTS [highlight]. #VALUE! on bad input/syntax; use .FLOAT on 2016-2021.", IsMacroType = true)]
    public static object Img(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesImgDesc)] string smiles,
        [ExcelArgument(Name = "style", Description = ArgStyleDesc)] object? style = null,
        [ExcelArgument(Name = "highlight", Description = ArgHighlightDesc)] object? highlight = null)
        => EvaluateImageUdf("SMILES2IMG", smiles, style, highlight);
}
