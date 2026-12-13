using ExcelDna.Integration;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "SMILES2HEAVY", Category = "SMILES", IsThreadSafe = true,
        Description = "Heavy (non-hydrogen) atom count (integer, offline RDKit) for strict SMILES. Evaluates salts as drawn; #VALUE! if not SMILES.", IsMacroType = false)]
    public static object SmilesHeavy(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
        => EvaluateSmilesProperty(smiles, "SMILES2HEAVY", info => info.HeavyAtomCount);
}
