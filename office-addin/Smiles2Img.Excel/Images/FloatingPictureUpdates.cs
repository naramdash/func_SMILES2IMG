using System;
using System.Collections.Generic;
using System.Linq;
using ExcelDna.Integration;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel.Images;

// Pictures can only be changed after calculation. Requests are coalesced per cell
// (the latest wins) and applied in one macro, indexing each sheet's pictures once.
internal static class FloatingPictureUpdates
{
    private readonly struct Pending(ExcelReference caller, string? key, string? smiles, byte[]? png)
    {
        public ExcelReference Caller { get; } = caller;
        public string? Key { get; } = key;
        public string? Smiles { get; } = smiles;
        public byte[]? Png { get; } = png;
    }

    private static readonly CoalescedExcelMacroQueue<Pending> MacroQueue =
        new("SMILES2IMG.FLOAT batch flush error", FlushBatch);

    internal static void Place(ExcelReference caller, string key, string smiles, byte[] png)
        => MacroQueue.Enqueue(caller, new Pending(caller, key, smiles, png));

    internal static void Remove(ExcelReference caller)
        => MacroQueue.Enqueue(caller, new Pending(caller, null, null, null));

    internal static void ClearPending() => MacroQueue.Clear();

    private static void FlushBatch(MSExcel.Application application, Dictionary<string, Pending> batch)
    {
        var screenUpdating = application.ScreenUpdating;
        try
        {
            application.ScreenUpdating = false;
            foreach (var group in batch.Values.GroupBy(item => item.Caller.SheetId))
            {
                try
                {
                    var sheet = ExcelCallerResolver.ResolveWorksheet(application, group.First().Caller);
                    if (sheet == null)
                    {
                        DiagnosticLog.Warn("FloatUpdates", "ResolveWorksheet returned null for SheetId=" + group.First().Caller.SheetId);
                        continue;
                    }
                    var index = FloatingPictures.Index(sheet);
                    foreach (var item in group)
                    {
                        try
                        {
                            var cell = (MSExcel.Range)sheet.Cells[item.Caller.RowFirst + 1, item.Caller.ColumnFirst + 1];
                            FloatingPictures.Sync(sheet, cell, item.Key, item.Smiles, item.Png, index);
                        }
                        catch (Exception error)
                        {
                            DiagnosticLog.Warn("FloatUpdates", "SMILES2IMG.FLOAT picture update: " + error.Message);
                        }
                    }
                }
                catch (Exception error)
                {
                    DiagnosticLog.Warn("FloatUpdates", "SMILES2IMG.FLOAT sheet update: " + error.Message);
                }
            }
        }
        finally
        {
            try { application.ScreenUpdating = screenUpdating; } catch { }
        }
    }
}
