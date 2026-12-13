using ExcelDna.Integration;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "SMILES2AROMATIC", Category = "SMILES", IsThreadSafe = true,
        Description = "Aromatic ring count (SymmSSSR integer, offline RDKit aromaticity model) for strict SMILES. #VALUE! if not SMILES; #N/A on queries/reactions.", IsMacroType = false)]
    public static object SmilesAromatic(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
        => EvaluateSmilesProperty(smiles, "SMILES2AROMATIC", info => info.AromaticRingCount);
}
