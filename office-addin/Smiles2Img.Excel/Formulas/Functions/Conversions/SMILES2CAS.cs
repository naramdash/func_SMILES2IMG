using ExcelDna.Integration;
using Smiles2Img.Rendering;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "SMILES2CAS", Category = "SMILES",
        Description = "Representative CAS Registry Number for strict SMILES (built-in catalog offline; else PubChem synonyms 30d cache — verify for regulatory use). #VALUE! if not SMILES; #N/A if offline/unknown.", IsMacroType = false)]
    public static object SmilesCas(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
    {
        if (IsWizard()) return "SMILES2CAS";
        if (!MoleculeRenderer.IsStrictSmilesFormulaInput(smiles))
            return ExcelError.ExcelErrorValue;
        return EvaluateSmilesToCasAsyncAware(smiles, "SMILES2CAS");
    }
}
