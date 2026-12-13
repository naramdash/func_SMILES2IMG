using ExcelDna.Integration;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "SMILES2FORMULA", Category = "SMILES", IsThreadSafe = true,
        Description = "Hill chemical formula (text, offline RDKit) for strict SMILES. Salts & net ion charges included as drawn; #VALUE! if not SMILES.", IsMacroType = false)]
    public static object SmilesFormula(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
        => EvaluateSmilesProperty(smiles, "SMILES2FORMULA",
            info => !string.IsNullOrWhiteSpace(info.Formula) ? info.Formula : null);
}
