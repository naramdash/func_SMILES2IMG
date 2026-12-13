using System;
using ExcelDna.Integration;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "SMILES2LOGP", Category = "SMILES", IsThreadSafe = true,
        Description = "Predicted LogP (Wildman-Crippen, 2 dec, offline RDKit) for strict SMILES (not experimental/XLogP3); #VALUE! if not SMILES; #N/A on metals/reactions.", IsMacroType = false)]
    public static object SmilesLogP(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles)
        => EvaluateSmilesProperty(smiles, "SMILES2LOGP",
            info => info.HasLogP ? Math.Round(info.LogP, 2, MidpointRounding.AwayFromZero) : (object?)null);
}
