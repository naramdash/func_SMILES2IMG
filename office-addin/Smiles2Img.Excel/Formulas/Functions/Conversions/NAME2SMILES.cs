using ExcelDna.Integration;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "NAME2SMILES", Category = "SMILES",
        Description = "Resolves name/CAS to canonical SMILES. Built-in offline catalog + CAS checksum; else PubChem API (30d cache, #N/A if offline/unknown).", IsMacroType = false)]
    public static object NameSmiles(
        [ExcelArgument(Name = "name", Description = ArgNameDesc)] string name)
    {
        if (IsWizard()) return "NAME2SMILES";
        if (string.IsNullOrWhiteSpace(name)) return ExcelError.ExcelErrorValue;
        try
        {
            return TryResolveNameToSmilesAsyncAware("NAME2SMILES", "NAME2SMILES", name, TryGetCallerWorkbookKey(), out var smiles, out var earlyReturn)
                ? smiles!
                : earlyReturn;
        }
        catch
        {
            return ExcelError.ExcelErrorValue;
        }
    }
}
