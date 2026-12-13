using System;
using ExcelDna.Integration;
using Smiles2Img.Rendering;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "SMILES2TPSA", Category = "SMILES", IsThreadSafe = true,
        Description = "Ertl TPSA in Å² (2 dec, offline RDKit) for strict SMILES. FALSE=N/O only (RDKit); TRUE=+S/P (PubChem). #VALUE! on bad input/flag; #N/A on metals/reactions.", IsMacroType = false)]
    public static object SmilesTpsa(
        [ExcelArgument(Name = "smiles", Description = ArgSmilesScalarDesc)] string smiles,
        [ExcelArgument(Name = "include_sp", Description = ArgTpsaIncludeSpDesc)] object? includeSp = null)
    {
        if (IsWizard()) return "SMILES2TPSA";
        if (!MoleculeRenderer.IsStrictSmilesFormulaInput(smiles)) return ExcelError.ExcelErrorValue;
        if (includeSp is ExcelError err) return err;
        if (!TryParseIncludeSp(includeSp, out var sp)) return ExcelError.ExcelErrorValue;
        return EvaluateMoleculePropertyCore(smiles, "SMILES2TPSA",
            info => sp
                ? (info.HasTpsaWithSP ? Math.Round(info.TpsaWithSP, 2, MidpointRounding.AwayFromZero) : (object?)null)
                : (info.HasTpsa ? Math.Round(info.Tpsa, 2, MidpointRounding.AwayFromZero) : (object?)null));
    }
}
