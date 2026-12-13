using ExcelDna.Integration;
using Smiles2Img.Rendering;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "SMILES2INCHI", Category = "SMILES", IsThreadSafe = true,
        Description = "Standard IUPAC InChI (1S text, offline) for strict SMILES. #VALUE! if not SMILES; #N/A on queries/reactions or invalid structures.", IsMacroType = false)]
    public static object SmilesInchi(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
    {
        if (IsWizard()) return "SMILES2INCHI";
        if (!MoleculeRenderer.IsStrictSmilesFormulaInput(smiles)) return ExcelError.ExcelErrorValue;
        try
        {
            var inchi = MoleculeRenderer.TryConvertToInchi(smiles);
            return !string.IsNullOrEmpty(inchi) ? inchi! : ExcelError.ExcelErrorNA;
        }
        catch
        {
            return ExcelError.ExcelErrorValue;
        }
    }
}
