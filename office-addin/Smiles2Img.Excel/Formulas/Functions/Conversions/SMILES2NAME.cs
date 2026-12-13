using ExcelDna.Integration;
using Smiles2Img.Rendering;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "SMILES2NAME", Category = "SMILES",
        Description = "Substance name for strict SMILES (built-in common compounds offline; else PubChem API with 30d cache). #VALUE! if not SMILES; #N/A if offline/unknown/reaction.", IsMacroType = false)]
    public static object SmilesName(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
    {
        if (IsWizard()) return "SMILES2NAME";
        if (!MoleculeRenderer.IsStrictSmilesFormulaInput(smiles)) return ExcelError.ExcelErrorValue;
        return EvaluateNamePropertyAsyncAware(smiles, "SMILES2NAME");
    }
}
