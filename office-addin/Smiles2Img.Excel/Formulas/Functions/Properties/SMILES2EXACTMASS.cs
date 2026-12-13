using System;
using ExcelDna.Integration;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "SMILES2EXACTMASS", Category = "SMILES", IsThreadSafe = true,
        Description = "Monoisotopic exact mass in Da (4 dec, offline RDKit; includes electron-mass correction on ions) for strict SMILES. #VALUE! if not SMILES.", IsMacroType = false)]
    public static object SmilesExactMass(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
        => EvaluateSmilesProperty(smiles, "SMILES2EXACTMASS",
            info => info.ExactMass > 0 ? Math.Round(info.ExactMass, 4, MidpointRounding.AwayFromZero) : (object?)null);
}
