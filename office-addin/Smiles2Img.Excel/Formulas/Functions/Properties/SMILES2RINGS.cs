using ExcelDna.Integration;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "SMILES2RINGS", Category = "SMILES", IsThreadSafe = true,
        Description = "Total ring count (SymmSSSR integer, offline RDKit) for strict SMILES. Evaluates salts as drawn; #VALUE! if not SMILES.", IsMacroType = false)]
    public static object SmilesRings(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
        => EvaluateSmilesProperty(smiles, "SMILES2RINGS", info => info.RingCount);
}
