using ExcelDna.Integration;
using Smiles2Img.Rendering;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "SMILES.MATCH", Category = "SMILES", IsThreadSafe = true,
        Description = "Offline SMARTS/SMILES substructure match (RDKit, stereo-aware) -> TRUE/FALSE for strict SMILES target. #VALUE! if not SMILES, bad syntax, or reaction.", IsMacroType = false)]
    public static object SmilesMatch(
        [ExcelArgument(Name = "target", Description = "Strict SMILES target string/cell. Returns #VALUE! if input is not SMILES, invalid syntax, or a reaction.")] string target,
        [ExcelArgument(Name = "query", Description = ArgSmartsQueryDesc)] string query)
    {
        if (IsWizard()) return "SMILES.MATCH";
        if (!MoleculeRenderer.IsStrictSmilesFormulaInput(target))
            return ExcelError.ExcelErrorValue;
        return EvaluateSubstructureMatchCore(target, query, "SMILES.MATCH");
    }
}
