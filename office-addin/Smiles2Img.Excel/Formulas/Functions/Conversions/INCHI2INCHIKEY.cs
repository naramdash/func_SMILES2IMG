using ExcelDna.Integration;
using Smiles2Img.Rendering;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "INCHI2INCHIKEY", Category = "SMILES", IsThreadSafe = true,
        Description = "27-char Standard InChIKey (text, offline) from strict IUPAC InChI for direct lossless deduplication. #VALUE! if not InChI.", IsMacroType = false)]
    public static object InchiKey(
        [ExcelArgument(Name = "inchi", Description = ArgInchiScalarDesc)] string inchi)
    {
        if (IsWizard()) return "INCHI2INCHIKEY";
        if (string.IsNullOrWhiteSpace(inchi) || !MoleculeRenderer.IsInchi(inchi)) return ExcelError.ExcelErrorValue;
        return EvaluateInchiKeyCore(inchi, "INCHI2INCHIKEY");
    }
}
