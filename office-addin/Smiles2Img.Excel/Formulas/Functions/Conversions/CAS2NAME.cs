using ExcelDna.Integration;
using Smiles2Img.Network;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "CAS2NAME", Category = "SMILES",
        Description = "Substance name from strict CAS Registry Number (built-in 115 compounds offline; else PubChem 30d cache). #VALUE! on invalid CAS/check digit; #N/A if offline/unknown.", IsMacroType = false)]
    public static object CasName(
        [ExcelArgument(Name = "cas", Description = ArgCasScalarDesc)] string cas)
    {
        if (IsWizard()) return "CAS2NAME";
        if (string.IsNullOrWhiteSpace(cas) || !PubChemResolver.IsValidCasNumber(cas))
            return ExcelError.ExcelErrorValue;
        try
        {
            return EvaluateAsyncPubChemLookup(
                "CAS2NAME",
                cas.Trim(),
                PubChemResolver.ResolveCasToNameOffline,
                (q, wb) => PubChemResolver.ResolveCasToName(q, documentKey: wb));
        }
        catch
        {
            return ExcelError.ExcelErrorValue;
        }
    }
}
