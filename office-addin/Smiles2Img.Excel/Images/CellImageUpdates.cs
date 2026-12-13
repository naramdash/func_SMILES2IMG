using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using ExcelDna.Integration;
using ExcelDna.Logging;
using Smiles2Img.Rendering;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel.Images;

// Coalesced batch macro queue for native in-cell image updates.
// Coalesces repeated cache misses per cell (latest wins) during a calculation wave and flushes
// them in a single macro pass per workbook, eliminating redundant COM lookups and Undo interruptions.
internal static class CellImageUpdates
{
    private static readonly Regex FormulaPattern = new(
        @"(?:^=\s*@?|!|\b)(?:_xll\.)?(?:SMILES2IMG|NAME2IMG)\s*\((?!\.FLOAT)",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private readonly struct PendingUpdate(ExcelReference caller, string key, string smiles, byte[] png)
    {
        public ExcelReference Caller { get; } = caller;
        public string Key { get; } = key;
        public string Smiles { get; } = smiles;
        public byte[] Png { get; } = png;
    }

    private static readonly object Gate = new();
    private static Dictionary<string, PendingUpdate> _pending = new(StringComparer.Ordinal);
    private static bool _flushScheduled;

    internal static bool IsNativeImageFormula(string? formula)
        => !string.IsNullOrEmpty(formula) && FormulaPattern.IsMatch(formula!);

    internal static void ClearPending()
    {
        lock (Gate)
        {
            _pending.Clear();
            _flushScheduled = false;
        }
    }

    internal static void Queue(ExcelReference caller, string smiles, RenderOptions options, byte[] png)
    {
        if (!AddIn.IsOpen) return;
        var key = CellImages.Key(smiles, options);
        var cellKey = ExcelCallerResolver.GetCellKey(caller);

        bool shouldSchedule = false;
        lock (Gate)
        {
            _pending[cellKey] = new PendingUpdate(caller, key, smiles, png);
            if (!_flushScheduled)
            {
                _flushScheduled = true;
                shouldSchedule = true;
            }
        }

        if (shouldSchedule)
            ExcelAsyncUtil.QueueAsMacro(FlushPending);
    }

    private static void FlushPending()
    {
        Dictionary<string, PendingUpdate> batch;
        lock (Gate)
        {
            batch = _pending;
            _pending = new Dictionary<string, PendingUpdate>(StringComparer.Ordinal);
            _flushScheduled = false;
        }

        if (!AddIn.IsOpen || batch.Count == 0) return;

        try
        {
            var application = (MSExcel.Application)ExcelDnaUtil.Application;
            var byWorkbook = new Dictionary<string, (MSExcel.Workbook Workbook, List<(string Key, string Smiles, byte[] Png)> Images, List<MSExcel.Range> Cells, HashSet<MSExcel.Worksheet> Sheets)>(
                StringComparer.OrdinalIgnoreCase);

            foreach (var sheetGroup in batch.Values.GroupBy(item => item.Caller.SheetId))
            {
                MSExcel.Worksheet? sheet;
                MSExcel.Workbook workbook;
                string prefix;
                try
                {
                    sheet = ExcelCallerResolver.ResolveWorksheet(application, sheetGroup.First().Caller);
                    if (sheet == null)
                    {
                        DiagnosticLog.Warn("CellImageUpdates", "ResolveWorksheet returned null for SheetId=" + sheetGroup.First().Caller.SheetId);
                        continue;
                    }
                    workbook = (MSExcel.Workbook)sheet.Parent;
                    prefix = "[" + workbook.Name + "]";
                }
                catch (Exception ex)
                {
                    LogDisplay.WriteLine("SMILES2IMG resolve pending sheet: " + ex.Message);
                    continue;
                }

                if (!byWorkbook.TryGetValue(prefix, out var bucket))
                {
                    bucket = (workbook, new List<(string, string, byte[])>(), new List<MSExcel.Range>(), new HashSet<MSExcel.Worksheet>());
                    byWorkbook[prefix] = bucket;
                }

                foreach (var item in sheetGroup)
                {
                    try
                    {
                        var cell = (MSExcel.Range)sheet.Cells[item.Caller.RowFirst + 1, item.Caller.ColumnFirst + 1];
                        if (cell.Formula is not string formula || !FormulaPattern.IsMatch(formula))
                            continue;

                        bucket.Images.Add((item.Key, item.Smiles, item.Png));
                        bucket.Cells.Add(cell);
                        bucket.Sheets.Add(sheet);
                    }
                    catch (Exception ex)
                    {
                        LogDisplay.WriteLine("SMILES2IMG resolve pending cell: " + ex.Message);
                    }
                }
            }

            if (byWorkbook.Count == 0) return;

            var prevScreen = application.ScreenUpdating;
            try
            {
                application.ScreenUpdating = false;
                foreach (var kvp in byWorkbook)
                {
                    var prefix = kvp.Key;
                    var (workbook, images, cells, sheets) = kvp.Value;
                    if (images.Count == 0) continue;

                    try
                    {
                        if (!CellImages.IsUnsupportedForWorkbook(prefix))
                            CellImages.PutBatch(workbook, prefix, images);
                    }
                    catch (Exception error)
                    {
                        LogDisplay.WriteLine("SMILES2IMG batch image update: " + error.Message);
                    }

                    // Mark all affected formula cells dirty and recalculate cleanly.
                    foreach (var cell in cells)
                    {
                        try { cell.Dirty(); } catch { }
                    }
                    if (cells.Count == 1)
                    {
                        try { cells[0].Calculate(); } catch { }
                    }
                    else
                    {
                        foreach (var ws in sheets)
                        {
                            try { ws.Calculate(); } catch { }
                        }
                    }
                }
            }
            finally
            {
                try { application.ScreenUpdating = prevScreen; } catch { }
            }
        }
        catch (Exception error)
        {
            LogDisplay.WriteLine("SMILES2IMG batch flush error: " + error.Message);
        }
        finally
        {
            bool scheduleFollowUp = false;
            lock (Gate)
            {
                if (AddIn.IsOpen && _pending.Count > 0 && !_flushScheduled)
                {
                    _flushScheduled = true;
                    scheduleFollowUp = true;
                }
            }
            if (scheduleFollowUp)
                ExcelAsyncUtil.QueueAsMacro(FlushPending);
        }
    }
}
