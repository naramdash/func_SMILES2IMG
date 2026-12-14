using System;
using ExcelDna.Integration;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel.Images;

/// <summary>
/// Shared helper for coalescing per-cell Excel macro update keys and reliably resolving
/// an <see cref="ExcelReference"/> to its COM <see cref="MSExcel.Worksheet"/> even when
/// workbook or sheet names contain spaces, quotes, or special characters.
/// </summary>
internal static class ExcelCallerResolver
{
    internal static string GetCellKey(ExcelReference caller)
        => $"{caller.SheetId}:{caller.RowFirst}:{caller.ColumnFirst}";

    internal static bool TryParseWorkbookAndSheet(string? rawSheetRef, out string bookName, out string sheetName)
    {
        bookName = "";
        sheetName = "";
        if (string.IsNullOrEmpty(rawSheetRef)) return false;

        var sheetRef = rawSheetRef!;
        if (sheetRef.Length >= 2 && sheetRef[0] == '\'' && sheetRef[sheetRef.Length - 1] == '\'')
            sheetRef = sheetRef.Substring(1, sheetRef.Length - 2).Replace("''", "'");

        int openBracket = sheetRef.IndexOf('[');
        int closeBracket = sheetRef.IndexOf(']');
        if (openBracket < 0 || closeBracket <= openBracket + 1)
            return false;

        bookName = sheetRef.Substring(openBracket + 1, closeBracket - openBracket - 1);
        sheetName = closeBracket + 1 < sheetRef.Length ? sheetRef.Substring(closeBracket + 1) : "";
        return !string.IsNullOrEmpty(bookName);
    }

    internal static MSExcel.Worksheet? ResolveWorksheet(MSExcel.Application application, ExcelReference caller)
    {
        try
        {
            var sheetRef = (string)XlCall.Excel(XlCall.xlSheetNm, caller);
            if (TryParseWorkbookAndSheet(sheetRef, out var bookName, out var sheetName) && !string.IsNullOrEmpty(sheetName))
            {
                try
                {
                    return (MSExcel.Worksheet)application.Workbooks[bookName].Worksheets[sheetName];
                }
                catch
                {
                    foreach (MSExcel.Workbook wb in application.Workbooks)
                    {
                        if (string.Equals(wb.Name, bookName, StringComparison.OrdinalIgnoreCase))
                            return (MSExcel.Worksheet)wb.Worksheets[sheetName];
                    }
                }
            }
        }
        catch { }

        try
        {
            var address = (string)XlCall.Excel(XlCall.xlfReftext, caller, true);
            return application.Range[address].Worksheet;
        }
        catch
        {
            return null;
        }
    }
}
