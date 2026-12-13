using ExcelDna.Integration;

namespace Smiles2Img.Excel.Formulas;

public static partial class FloatFunctions
{
    [ExcelFunction(Name = "SMILES2IMG.FLOAT", Category = "SMILES",
        Description = "[Excel 2016-2021] Cell-anchored floating 2D image (offline Indigo) for strict SMILES or >> reactions, key=value [style], SMARTS [highlight]. #VALUE! on bad input/syntax.", IsMacroType = true)]
    public static object ImgFloat(
        [ExcelArgument(Name = "smiles", Description = Functions.ArgSmilesImgDesc)] string smiles,
        [ExcelArgument(Name = "style", Description = Functions.ArgStyleDesc)] object? style = null,
        [ExcelArgument(Name = "highlight", Description = Functions.ArgHighlightDesc)] object? highlight = null)
        => EvaluateFloatImageUdf("SMILES2IMG.FLOAT", smiles, style, highlight);
}
