using ExcelDna.Integration;
using Smiles2Img.Network;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "CAS2SMILES", Category = "SMILES",
        Description = "Canonical SMILES from strict CAS Registry Number (built-in 115 compounds offline; else PubChem 30d cache). #VALUE! on invalid CAS/check digit; #N/A if offline/unknown.", IsMacroType = false)]
    public static object CasSmiles(
        [ExcelArgument(Name = "cas", Description = ArgCasScalarDesc)] string cas)
    {
        if (IsWizard()) return "CAS2SMILES";
        if (string.IsNullOrWhiteSpace(cas) || !PubChemResolver.IsValidCasNumber(cas))
            return ExcelError.ExcelErrorValue;
        try
        {
            return EvaluateAsyncPubChemLookup(
                "CAS2SMILES",
                cas.Trim(),
                PubChemResolver.ResolveCasToSmilesOffline,
                (q, wb) => PubChemResolver.ResolveCasToSmiles(q, documentKey: wb));
        }
        catch
        {
            return ExcelError.ExcelErrorValue;
        }
    }
}
