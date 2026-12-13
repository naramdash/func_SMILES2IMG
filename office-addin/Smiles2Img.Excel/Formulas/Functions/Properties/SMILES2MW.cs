using System;
using ExcelDna.Integration;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "SMILES2MW", Category = "SMILES", IsThreadSafe = true,
        Description = "Average molecular weight in g/mol (number, 2 dec, offline RDKit) for strict SMILES. Isotopes & salts included as drawn; #VALUE! if not SMILES.", IsMacroType = false)]
    public static object SmilesMW(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
        => EvaluateSmilesProperty(smiles, "SMILES2MW",
            info => info.MolecularWeight > 0 ? Math.Round(info.MolecularWeight, 2, MidpointRounding.AwayFromZero) : (object?)null);
}
