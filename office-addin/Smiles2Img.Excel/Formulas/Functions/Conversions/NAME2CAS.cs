using ExcelDna.Integration;
using Smiles2Img.Network;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "NAME2CAS", Category = "SMILES",
        Description = "Representative CAS Registry Number from substance name/alias (built-in catalog offline; else PubChem synonyms 30d cache — verify for regulatory use). #N/A if offline/unknown.", IsMacroType = false)]
    public static object NameCas(
        [ExcelArgument(Name = "name", Description = ArgNameDesc)] string name)
    {
        if (IsWizard()) return "NAME2CAS";
        if (string.IsNullOrWhiteSpace(name))
            return ExcelError.ExcelErrorValue;
        var q = name.Trim();
        if (PubChemResolver.IsNumericTriplet(q) && !PubChemResolver.IsValidCasNumber(q))
            return ExcelError.ExcelErrorNA;
        try
        {
            return EvaluateAsyncPubChemLookup(
                "NAME2CAS",
                q,
                PubChemResolver.ResolveNameToCasOffline,
                (key, wb) => PubChemResolver.ResolveNameToCas(key, documentKey: wb));
        }
        catch
        {
            return ExcelError.ExcelErrorValue;
        }
    }
}
