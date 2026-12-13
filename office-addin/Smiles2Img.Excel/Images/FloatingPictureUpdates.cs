using System;
using System.Collections.Generic;
using System.Linq;
using ExcelDna.Integration;
using ExcelDna.Logging;
using Smiles2Img.Excel;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel.Images;

// Pictures can only be changed after calculation. Requests are coalesced per cell
// (the latest wins) and applied in one macro, indexing each sheet's pictures once.
internal static class FloatingPictureUpdates
{
    private sealed class Pending(ExcelReference caller, string? key, string? smiles, byte[]? png)
    {
        public ExcelReference Caller { get; } = caller;
        public string? Key { get; } = key;
        public string? Smiles { get; } = smiles;
        public byte[]? Png { get; } = png;
    }

    private static readonly object Gate = new();
    private static Dictionary<string, Pending> pending = new();
    private static bool scheduled;

    internal static void Place(ExcelReference caller, string key, string smiles, byte[] png) => Enqueue(new Pending(caller, key, smiles, png));

    internal static void Remove(ExcelReference caller) => Enqueue(new Pending(caller, null, null, null));

    internal static void ClearPending()
    {
        lock (Gate)
        {
            pending.Clear();
            scheduled = false;
        }
    }

    private static void Enqueue(Pending item)
    {
        if (!AddIn.IsOpen) return;
        lock (Gate)
        {
            var cellKey = ExcelCallerResolver.GetCellKey(item.Caller);
            pending[cellKey] = item;
            if (scheduled) return;
            scheduled = true;
        }
        ExcelAsyncUtil.QueueAsMacro(Flush);
    }

    private static void Flush()
    {
        Dictionary<string, Pending> batch;
        lock (Gate)
        {
            batch = pending;
            pending = new Dictionary<string, Pending>();
            scheduled = false;
        }
        if (!AddIn.IsOpen || batch.Count == 0) return;

        var application = (MSExcel.Application)ExcelDnaUtil.Application;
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
            application.ScreenUpdating = screenUpdating;
        }
    }
}
