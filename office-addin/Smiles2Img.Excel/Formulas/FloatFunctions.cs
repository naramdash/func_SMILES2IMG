using System;
using ExcelDna.Integration;
using ExcelDna.Logging;
using Smiles2Img.Rendering;
using Smiles2Img.Network;
using Smiles2Img.Excel;
using Smiles2Img.Excel.Images;

namespace Smiles2Img.Excel.Formulas;

// Excel 2016/2019/2021 variant of SMILES2IMG: same 3-arg signature, but the molecule is a
// picture floating over the cell instead of a native in-cell image.
public static class FloatFunctions
{
    private static bool IsWizard() => AddIn.IsOpen && ExcelDnaUtil.IsInFunctionWizard();

    private static object EvaluateFloatImageUdf(
        string funcName,
        string? rawInput,
        object? style,
        object? highlight,
        bool strictSmiles = true)
    {
        if (IsWizard()) return funcName;
        if (XlCall.Excel(XlCall.xlfCaller) is not ExcelReference caller ||
            caller.RowFirst != caller.RowLast || caller.ColumnFirst != caller.ColumnLast)
            return ExcelError.ExcelErrorValue;

        if (string.IsNullOrWhiteSpace(rawInput) ||
            (strictSmiles && !MoleculeRenderer.IsStrictSmilesFormulaInput(rawInput)))
        {
            FloatingPictureUpdates.Remove(caller);
            return ExcelError.ExcelErrorValue;
        }

        if (!Functions.TryParseOptions(funcName, style, highlight, out var options, out var optionError))
        {
            FloatingPictureUpdates.Remove(caller);
            return optionError!;
        }

        try
        {
            var input = MoleculeRenderer.Normalize(rawInput!);
            var keySmiles = CellImages.Key(input, options);
            var pngSmiles = FloatingPictures.Render(keySmiles, () => MoleculeRenderer.Render(input, options));
            FloatingPictureUpdates.Place(caller, keySmiles, input, pngSmiles);
            return "";
        }
        catch (InvalidSmilesException ex)
        {
            LogDisplay.WriteLine($"{funcName}: " + ex.Message);
            FloatingPictureUpdates.Remove(caller);
            return ExcelError.ExcelErrorValue;
        }
        catch (Exception error)
        {
            LogDisplay.WriteLine($"{funcName}: " + error.Message);
            FloatingPictureUpdates.Remove(caller);
            return ExcelError.ExcelErrorNA;
        }
    }

    [ExcelFunction(Name = "SMILES2IMG.FLOAT", Category = "SMILES",
        Description = "[Excel 2016-2021] Cell-anchored floating 2D image (offline Indigo) for strict SMILES or >> reactions, key=value [style], SMARTS [highlight]. #VALUE! on bad input/syntax.", IsMacroType = true)]
    public static object ImgFloat(
        [ExcelArgument(Name = "smiles", Description = Functions.ArgSmilesImgDesc)] string smiles,
        [ExcelArgument(Name = "style", Description = Functions.ArgStyleDesc)] object? style = null,
        [ExcelArgument(Name = "highlight", Description = Functions.ArgHighlightDesc)] object? highlight = null)
        => EvaluateFloatImageUdf("SMILES2IMG.FLOAT", smiles, style, highlight, strictSmiles: true);

    [ExcelFunction(Name = "INCHI2IMG.FLOAT", Category = "SMILES",
        Description = "[Excel 2016-2021] Cell-anchored floating 2D image from strict IUPAC InChI (offline Indigo) with key=value [style] and SMARTS [highlight]. #VALUE! if not InChI or bad syntax.", IsMacroType = true)]
    public static object InchiImgFloat(
        [ExcelArgument(Name = "inchi", Description = Functions.ArgInchiImgDesc)] string inchi,
        [ExcelArgument(Name = "style", Description = Functions.ArgStyleDesc)] object? style = null,
        [ExcelArgument(Name = "highlight", Description = Functions.ArgHighlightDesc)] object? highlight = null)
    {
        if (IsWizard()) return "INCHI2IMG.FLOAT";
        if (XlCall.Excel(XlCall.xlfCaller) is not ExcelReference caller ||
            caller.RowFirst != caller.RowLast || caller.ColumnFirst != caller.ColumnLast)
            return ExcelError.ExcelErrorValue;
        if (string.IsNullOrWhiteSpace(inchi) || !MoleculeRenderer.IsInchi(inchi))
        {
            FloatingPictureUpdates.Remove(caller);
            return ExcelError.ExcelErrorValue;
        }
        return EvaluateFloatImageUdf("INCHI2IMG.FLOAT", inchi, style, highlight, strictSmiles: false);
    }

    [ExcelFunction(Name = "NAME2IMG.FLOAT", Category = "SMILES",
        Description = "[Excel 2016-2021] Cell-anchored floating 2D image from name/CAS with key=value [style] and SMARTS [highlight]. Offline catalog + PubChem (30d cache).", IsMacroType = true)]
    public static object NameImgFloat(
        [ExcelArgument(Name = "name", Description = Functions.ArgNameDesc)] string name,
        [ExcelArgument(Name = "style", Description = Functions.ArgStyleDesc)] object? style = null,
        [ExcelArgument(Name = "highlight", Description = Functions.ArgHighlightDesc)] object? highlight = null)
    {
        if (IsWizard()) return "NAME2IMG.FLOAT";
        if (XlCall.Excel(XlCall.xlfCaller) is not ExcelReference caller ||
            caller.RowFirst != caller.RowLast || caller.ColumnFirst != caller.ColumnLast)
            return ExcelError.ExcelErrorValue;
        if (string.IsNullOrWhiteSpace(name))
        {
            FloatingPictureUpdates.Remove(caller);
            return ExcelError.ExcelErrorValue;
        }
        if (!Functions.TryParseOptions("NAME2IMG.FLOAT", style, highlight, out _, out var optionError))
        {
            FloatingPictureUpdates.Remove(caller);
            return optionError!;
        }
        try
        {
            var q = name.Trim();
            var smiles = PubChemResolver.ResolveNameToSmilesOffline(q);
            if (string.IsNullOrWhiteSpace(smiles))
            {
                if (PubChemResolver.IsNumericTriplet(q) && !PubChemResolver.IsValidCasNumber(q))
                {
                    FloatingPictureUpdates.Remove(caller);
                    return ExcelError.ExcelErrorNA;
                }

                var wbKey = Functions.TryGetWorkbookKey(caller);
                if (!NetworkPolicyManager.CanUsePubChemForDocument(wbKey))
                {
                    NetworkPolicyManager.NotifyFormulaLookupBlocked("NAME2IMG.FLOAT", q, wbKey);
                    FloatingPictureUpdates.Remove(caller);
                    return ExcelError.ExcelErrorNA;
                }

                if (AddIn.IsOpen)
                {
                    var asyncSmiles = ExcelAsyncUtil.Run("NAME2IMG_FLOAT_LOOKUP", new object[] { q, wbKey ?? "", NetworkPolicyManager.OnlineGeneration }, () =>
                    {
                        var remote = PubChemResolver.ResolveNameToSmiles(q, documentKey: wbKey);
                        return !string.IsNullOrWhiteSpace(remote) ? (object)remote! : ExcelError.ExcelErrorNA;
                    });
                    if (asyncSmiles is string resolved && !string.IsNullOrWhiteSpace(resolved))
                        smiles = resolved;
                    else
                    {
                        if (asyncSmiles is ExcelError) FloatingPictureUpdates.Remove(caller);
                        return asyncSmiles;
                    }
                }
                else
                {
                    smiles = PubChemResolver.ResolveNameToSmiles(q, documentKey: wbKey);
                }
            }
            if (string.IsNullOrWhiteSpace(smiles))
            {
                FloatingPictureUpdates.Remove(caller);
                return ExcelError.ExcelErrorNA;
            }
            return EvaluateFloatImageUdf("NAME2IMG.FLOAT", smiles!, style, highlight, strictSmiles: true);
        }
        catch (Exception ex)
        {
            LogDisplay.WriteLine("NAME2IMG.FLOAT: " + ex.Message);
            FloatingPictureUpdates.Remove(caller);
            return ExcelError.ExcelErrorNA;
        }
    }

    [ExcelCommand(MenuName = "SMILES", MenuText = "Refit floating images")]
    public static void RefitFloatingImages()
    {
        try { FloatingPictures.RefitActiveSheet(); }
        catch (Exception error) { LogDisplay.WriteLine("SMILES2IMG.FLOAT refit: " + error.Message); }
    }
}
