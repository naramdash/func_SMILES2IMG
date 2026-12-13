using System;
using ExcelDna.Integration;
using ExcelDna.Logging;
using Smiles2Img.Excel.Images;

namespace Smiles2Img.Excel.Formulas;

public static partial class FloatFunctions
{
    [ExcelFunction(Name = "NAME2IMG.FLOAT", Category = "SMILES",
        Description = "[Excel 2016-2021] Cell-anchored floating 2D image from name/CAS with key=value [style] and SMARTS [highlight]. Offline catalog + PubChem (30d cache).", IsMacroType = true)]
    public static object NameImgFloat(
        [ExcelArgument(Name = "name", Description = Functions.ArgNameDesc)] string name,
        [ExcelArgument(Name = "style", Description = Functions.ArgStyleDesc)] object? style = null,
        [ExcelArgument(Name = "highlight", Description = Functions.ArgHighlightDesc)] object? highlight = null)
    {
        if (Functions.IsWizard()) return "NAME2IMG.FLOAT";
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
            if (!Functions.TryResolveNameToSmilesAsyncAware("NAME2IMG.FLOAT", "NAME2IMG_FLOAT_LOOKUP", name, Functions.TryGetWorkbookKey(caller), out var smiles, out var earlyReturn))
            {
                if (earlyReturn is ExcelError)
                    FloatingPictureUpdates.Remove(caller);
                return earlyReturn;
            }
            return EvaluateFloatImageUdf("NAME2IMG.FLOAT", smiles!, style, highlight);
        }
        catch (Exception ex)
        {
            LogDisplay.WriteLine("NAME2IMG.FLOAT: " + ex.Message);
            FloatingPictureUpdates.Remove(caller);
            return ExcelError.ExcelErrorNA;
        }
    }
}
