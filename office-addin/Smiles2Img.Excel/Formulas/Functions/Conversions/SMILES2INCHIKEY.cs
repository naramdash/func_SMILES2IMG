using ExcelDna.Integration;
using Smiles2Img.Rendering;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "SMILES2INCHIKEY", Category = "SMILES", IsThreadSafe = true,
        Description = "27-char Standard InChIKey (text, offline) from strict SMILES for deduplication (COUNTIF/XLOOKUP). #VALUE! if not SMILES; #N/A on queries/reactions.", IsMacroType = false)]
    public static object SmilesInchiKey(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
    {
        if (IsWizard()) return "SMILES2INCHIKEY";
        if (!MoleculeRenderer.IsStrictSmilesFormulaInput(smiles)) return ExcelError.ExcelErrorValue;
        return EvaluateInchiKeyCore(smiles, "SMILES2INCHIKEY");
    }
}
