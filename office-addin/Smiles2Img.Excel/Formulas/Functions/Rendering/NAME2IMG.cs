using System;
using ExcelDna.Integration;
using ExcelDna.Logging;
using Smiles2Img.Excel.Images;

namespace Smiles2Img.Excel.Formulas;

public static partial class Functions
{
    [ExcelFunction(Name = "NAME2IMG", Category = "SMILES",
        Description = "[Excel 365/2024+] In-cell 2D image from name/CAS with key=value [style] and SMARTS [highlight]. Offline catalog + PubChem (30d cache). Use .FLOAT on Excel 2016-2021.", IsMacroType = true)]
    public static object NameImg(
        [ExcelArgument(Name = "name", Description = ArgNameDesc)] string name,
        [ExcelArgument(Name = "style", Description = ArgStyleDesc)] object? style = null,
        [ExcelArgument(Name = "highlight", Description = ArgHighlightDesc)] object? highlight = null)
    {
        if (IsWizard()) return "NAME2IMG";
        if (XlCall.Excel(XlCall.xlfCaller) is not ExcelReference caller ||
            caller.RowFirst != caller.RowLast || caller.ColumnFirst != caller.ColumnLast)
            return ExcelError.ExcelErrorValue;
        if (CellImages.IsUnsupportedForSheet(caller.SheetId)) return CellImages.UnsupportedMessage;
        if (string.IsNullOrWhiteSpace(name)) return ExcelError.ExcelErrorValue;
        if (!TryParseOptions("NAME2IMG", style, highlight, out _, out var optionError))
            return optionError!;

        try
        {
            if (!TryResolveNameToSmilesAsyncAware("NAME2IMG", "NAME2IMG_LOOKUP", name, TryGetWorkbookKey(caller), out var smiles, out var earlyReturn))
                return earlyReturn;
            return EvaluateImageUdf("NAME2IMG", smiles!, style, highlight);
        }
        catch (Exception ex)
        {
            LogDisplay.WriteLine("NAME2IMG: " + ex.Message);
            return ExcelError.ExcelErrorNA;
        }
    }
}
