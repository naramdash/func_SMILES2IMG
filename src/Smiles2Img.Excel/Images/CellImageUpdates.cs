using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using ExcelDna.Integration;
using ExcelDna.Logging;
using Smiles2Img.Rendering;
using Smiles2Img.Excel;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel.Images;

// Coalesced batch macro queue for native in-cell image updates.
// Accumulates all cache misses during a calculation wave and flushes them in a single macro
// pass per workbook, eliminating O(N) Workbooks.Open COM round-trips and Undo interruptions.
internal static class CellImageUpdates
{
    private static readonly Regex FormulaPattern = new(
        @"(?:^=\s*@?|!|\b)(?:_xll\.)?(?:SMILES2IMG|KET2IMG|INCHI2IMG|NAME2IMG)\s*\((?!\.FLOAT)",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private readonly struct PendingUpdate
    {
        public ExcelReference Caller { get; }
        public string Key { get; }
        public string Smiles { get; }
        public byte[] Png { get; }

        public PendingUpdate(ExcelReference caller, string key, string smiles, byte[] png)
        {
            Caller = caller;
            Key = key;
            Smiles = smiles;
            Png = png;
        }
    }

    private static readonly ConcurrentQueue<PendingUpdate> Pending = new();
    private static int _flushScheduled;

    internal static bool IsNativeImageFormula(string? formula)
        => !string.IsNullOrEmpty(formula) && FormulaPattern.IsMatch(formula!);

    internal static void ClearPending()
    {
        while (Pending.TryDequeue(out _)) { }
        Interlocked.Exchange(ref _flushScheduled, 0);
    }

    internal static void Queue(ExcelReference caller, string smiles, RenderOptions options, byte[] png)
    {
        var key = CellImages.Key(smiles, options);
        Pending.Enqueue(new PendingUpdate(caller, key, smiles, png));

        if (Interlocked.CompareExchange(ref _flushScheduled, 1, 0) == 0)
        {
            ExcelAsyncUtil.QueueAsMacro(FlushPending);
        }
    }

    private static void FlushPending()
    {
        // Reset scheduling flag BEFORE draining so new misses arriving during flush schedule a follow-up wave.
        Interlocked.Exchange(ref _flushScheduled, 0);
        if (!AddIn.IsOpen) return;

        var drained = new List<PendingUpdate>();
        while (Pending.TryDequeue(out var item))
            drained.Add(item);

        if (drained.Count == 0) return;

        try
        {
            var application = (MSExcel.Application)ExcelDnaUtil.Application;
            var byWorkbook = new Dictionary<string, (MSExcel.Workbook Workbook, List<(string Key, string Smiles, byte[] Png)> Images, List<MSExcel.Range> Cells)>(
                StringComparer.OrdinalIgnoreCase);
            var seenCells = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var item in drained)
            {
                try
                {
                    var address = (string)XlCall.Excel(XlCall.xlfReftext, item.Caller, true);
                    var cell = application.Range[address];
                    if (cell.Formula is not string formula || !FormulaPattern.IsMatch(formula))
                        continue;

                    var workbook = (MSExcel.Workbook)cell.Worksheet.Parent;
                    var prefix = "[" + workbook.Name + "]";
                    if (!byWorkbook.TryGetValue(prefix, out var bucket))
                    {
                        bucket = (workbook, new List<(string, string, byte[])>(), new List<MSExcel.Range>());
                        byWorkbook[prefix] = bucket;
                    }

                    bucket.Images.Add((item.Key, item.Smiles, item.Png));
                    if (seenCells.Add(address))
                        bucket.Cells.Add(cell);
                }
                catch (Exception ex)
                {
                    LogDisplay.WriteLine("SMILES2IMG resolve pending cell: " + ex.Message);
                }
            }

            foreach (var kvp in byWorkbook)
            {
                var prefix = kvp.Key;
                var (workbook, images, cells) = kvp.Value;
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
                var prevScreen = application.ScreenUpdating;
                try
                {
                    application.ScreenUpdating = false;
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
                        var sheets = new HashSet<MSExcel.Worksheet>();
                        foreach (var cell in cells)
                        {
                            try { sheets.Add(cell.Worksheet); } catch { }
                        }
                        foreach (var ws in sheets)
                        {
                            try { ws.Calculate(); } catch { }
                        }
                    }
                }
                finally
                {
                    try { application.ScreenUpdating = prevScreen; } catch { }
                }
            }
        }
        catch (Exception error)
        {
            LogDisplay.WriteLine("SMILES2IMG batch flush error: " + error.Message);
        }
        finally
        {
            if (!Pending.IsEmpty && Interlocked.CompareExchange(ref _flushScheduled, 1, 0) == 0)
            {
                ExcelAsyncUtil.QueueAsMacro(FlushPending);
            }
        }
    }
}
