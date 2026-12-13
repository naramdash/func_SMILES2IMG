using System;
using ExcelDna.Integration;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "SMILES2FSP3", Category = "SMILES", IsThreadSafe = true,
        Description = "Fraction of sp3 carbons (sp3 C / total C, 0.00-1.00, 2 dec, offline RDKit) for strict SMILES. Returns 0.00 for carbon-free molecules; #VALUE! if not SMILES.", IsMacroType = false)]
    public static object SmilesFsp3(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
        => EvaluateSmilesProperty(smiles, "SMILES2FSP3", info => Math.Round(info.Fsp3, 2, MidpointRounding.AwayFromZero));
}
