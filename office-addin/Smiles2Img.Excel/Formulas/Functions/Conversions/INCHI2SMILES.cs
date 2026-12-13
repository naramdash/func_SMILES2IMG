using ExcelDna.Integration;
using Smiles2Img.Rendering;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "INCHI2SMILES", Category = "SMILES", IsThreadSafe = true,
        Description = "Canonical SMILES (text, offline) from strict IUPAC InChI. Bridge to SMILES2* formulas; InChI=1S mobile-H may pick alternate amide/enol tautomer. #VALUE! if not InChI.", IsMacroType = false)]
    public static object InchiSmiles(
        [ExcelArgument(Name = "inchi", Description = ArgInchiScalarDesc)] string inchi)
    {
        if (IsWizard()) return "INCHI2SMILES";
        if (string.IsNullOrWhiteSpace(inchi) || !MoleculeRenderer.IsInchi(inchi)) return ExcelError.ExcelErrorValue;
        try
        {
            var smiles = MoleculeRenderer.TryConvertToSmiles(inchi);
            return !string.IsNullOrEmpty(smiles) ? smiles! : ExcelError.ExcelErrorNA;
        }
        catch
        {
            return ExcelError.ExcelErrorValue;
        }
    }
}
