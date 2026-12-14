using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using ExcelDna.Integration;
using ExcelDna.Logging;
using Smiles2Img.Rendering;
using Smiles2Img.UI;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel.Images;

// XLLs can return references to rich-value cells. Store local images on a private
// hidden worksheet and return cell references, leaving user formulas intact.
// Column A holds the rich-value image, B holds the deterministic key, and C holds SMILES/KET.
internal static class CellImages
{
    internal const string SheetName = "__SMILES2IMG";
    private const int BatchChunkSize = 80;
    internal const string UnsupportedMessage = "Needs Excel 2024/365: use SMILES2IMG.FLOAT";

    // Per-workbook capability tracking (replaces session-global contamination from .xls files).
    private static readonly ConcurrentDictionary<string, bool> WorkbookUnsupported = new(StringComparer.OrdinalIgnoreCase);
    private static readonly ConcurrentDictionary<string, bool> WorkbookVerifiedSupported = new(StringComparer.OrdinalIgnoreCase);
    // O(1) verified row index: (WorkbookPrefix, Key) -> 1-based row in __SMILES2IMG.
    private static readonly ConcurrentDictionary<(string WorkbookPrefix, string Key), int> RowIndexCache = new();
    private static volatile bool _lastKnownUnsupported;

    internal static bool NativeImagesUnsupported
    {
        get => _lastKnownUnsupported;
        set => _lastKnownUnsupported = value;
    }

    internal static bool IsUnsupportedForSheet(IntPtr sheetId)
    {
        try
        {
            var prefix = PrefixFromSheetId(sheetId);
            if (!string.IsNullOrEmpty(prefix) && WorkbookUnsupported.TryGetValue(prefix, out var unsupported))
                return unsupported;
        }
        catch { }
        return false;
    }

    internal static bool IsUnsupportedForWorkbook(string workbookPrefix) =>
        !string.IsNullOrEmpty(workbookPrefix) &&
        WorkbookUnsupported.TryGetValue(workbookPrefix, out var unsupported) &&
        unsupported;

    internal static bool IsUnsupportedForWorkbook(MSExcel.Workbook? workbook)
    {
        if (workbook == null) return _lastKnownUnsupported;
        try
        {
            var name = workbook.Name;
            if (!string.IsNullOrWhiteSpace(name))
            {
                var prefix = "[" + name + "]";
                if (WorkbookUnsupported.TryGetValue(prefix, out var unsupported))
                    return unsupported;
                if (WorkbookVerifiedSupported.ContainsKey(prefix))
                    return false;
                // Legacy .xls binary workbooks never support Excel 365 rich cell images.
                if (name.EndsWith(".xls", StringComparison.OrdinalIgnoreCase))
                    return true;
            }
        }
        catch { }
        return _lastKnownUnsupported;
    }

    internal static void ClearSessionCaches()
    {
        WorkbookUnsupported.Clear();
        WorkbookVerifiedSupported.Clear();
        RowIndexCache.Clear();
        _lastKnownUnsupported = false;
    }

    internal static ExcelReference? Find(ExcelReference caller, string smiles, RenderOptions options)
    {
        var prefix = Prefix(caller);
        var sheet = prefix + SheetName;
        var key = Key(smiles, options);

        // Fast path: O(1) verification against cached row index (single cell read, immune to closed/reopened workbooks).
        if (RowIndexCache.TryGetValue((prefix, key), out int cachedRow) && cachedRow >= 2)
        {
            try
            {
                var keyCellRef = new ExcelReference(cachedRow - 1, cachedRow - 1, 1, 1, sheet);
                if (keyCellRef.GetValue() is string existingKey &&
                    string.Equals(existingKey, key, StringComparison.OrdinalIgnoreCase))
                {
                    return new ExcelReference(cachedRow - 1, cachedRow - 1, 0, 0, sheet);
                }
                RowIndexCache.TryRemove((prefix, key), out _);
            }
            catch
            {
                RowIndexCache.TryRemove((prefix, key), out _);
            }
        }

        try
        {
            var keys = new ExcelReference(0, 1048575, 1, 1, sheet);
            if (XlCall.Excel(XlCall.xlfMatch, key, keys, 0) is double position)
            {
                int row = (int)position;
                RowIndexCache[(prefix, key)] = row;
                return new ExcelReference(row - 1, row - 1, 0, 0, sheet);
            }
            return null;
        }
        catch (XlCallException)
        {
            try
            {
                // Fallback for .xls compatibility mode workbooks (max 65,536 rows).
                var keysLegacy = new ExcelReference(0, 65535, 1, 1, sheet);
                if (XlCall.Excel(XlCall.xlfMatch, key, keysLegacy, 0) is double position)
                {
                    int row = (int)position;
                    RowIndexCache[(prefix, key)] = row;
                    return new ExcelReference(row - 1, row - 1, 0, 0, sheet);
                }
                return null;
            }
            catch (XlCallException) { return null; } // cache sheet does not exist yet
        }
    }

    /// <summary>
    /// Injects multiple unique PNG images into a workbook's hidden __SMILES2IMG cache sheet
    /// in chunked OpenXML batches (1 Workbooks.Open per chunk, 1 bulk 2D B:C write per chunk).
    /// Must only be called from a queued Excel macro, never during worksheet calculation.
    /// </summary>
    internal static void PutBatch(
        MSExcel.Workbook workbook,
        string workbookPrefix,
        IReadOnlyList<(string Key, string Smiles, byte[] Png)> items)
    {
        if (items == null || items.Count == 0) return;
        if (IsUnsupportedForWorkbook(workbookPrefix)) return;

        var application = (MSExcel.Application)ExcelDnaUtil.Application;
        object? previousSheet = null;
        object? previousSelection = null;
        try { previousSheet = application.ActiveSheet; } catch { }
        try { previousSelection = application.Selection; } catch { }

        var screenUpdating = application.ScreenUpdating;
        var enableEvents = application.EnableEvents;
        var displayAlerts = application.DisplayAlerts;
        var prevCalc = MSExcel.XlCalculation.xlCalculationAutomatic;
        bool hasCalc = false;
        try { prevCalc = application.Calculation; hasCalc = true; } catch { }

        MSExcel.Worksheet? store = null;
        try
        {
            application.ScreenUpdating = false;
            application.EnableEvents = false;
            application.DisplayAlerts = false;
            if (hasCalc)
            {
                try { application.Calculation = MSExcel.XlCalculation.xlCalculationManual; } catch { }
            }

            store = GetStore(workbook);
            store.Visible = MSExcel.XlSheetVisibility.xlSheetVisible;
            workbook.Activate();
            store.Activate();

            // Read existing keys once in bulk to skip any already cached on this workbook.
            var lastRow = ((MSExcel.Range)store.Cells[store.Rows.Count, 2]).End[MSExcel.XlDirection.xlUp].Row;
            var existingKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (lastRow >= 2)
            {
                object? rawKeys = store.Range[$"B2:B{lastRow}"].Value2;
                if (rawKeys is object[,] arr)
                {
                    int rows = arr.GetLength(0);
                    for (int r = 1; r <= rows; r++)
                    {
                        if (arr[r, 1] is string k && !string.IsNullOrEmpty(k))
                        {
                            existingKeys.Add(k);
                            RowIndexCache[(workbookPrefix, k)] = r + 1;
                        }
                    }
                }
                else if (rawKeys is string singleKey && !string.IsNullOrEmpty(singleKey))
                {
                    existingKeys.Add(singleKey);
                    RowIndexCache[(workbookPrefix, singleKey)] = 2;
                }
            }

            var toInsert = new List<(string Key, string Smiles, byte[] Png)>(items.Count);
            var seenInBatch = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var item in items)
            {
                if (!existingKeys.Contains(item.Key) && seenInBatch.Add(item.Key))
                    toInsert.Add(item);
            }

            if (toInsert.Count == 0) return;

            int nextRow = lastRow + 1;
            bool verifiedCapability = WorkbookVerifiedSupported.ContainsKey(workbookPrefix);

            for (int offset = 0; offset < toInsert.Count; offset += BatchChunkSize)
            {
                int chunkCount = Math.Min(BatchChunkSize, toInsert.Count - offset);
                var chunkPngs = new byte[chunkCount][];
                for (int i = 0; i < chunkCount; i++)
                    chunkPngs[i] = toInsert[offset + i].Png;

                var startCell = (MSExcel.Range)store.Cells[nextRow, 1];
                NativeImageWorkbook.CopyBatchTo(startCell, chunkPngs);

                // Verify rich-image capability once per workbook (first inserted cell).
                if (!verifiedCapability)
                {
                    var isInvalid = startCell.Value2 == null ||
                                    (startCell.Value2 is string value && value.Length == 0) ||
                                    (store.Evaluate("TYPE(A" + nextRow + ")") is double type && type == 16);

                    if (isInvalid && !HoldsRichValue(startCell))
                    {
                        WorkbookUnsupported[workbookPrefix] = true;
                        // Only set global fallback for non-.xls workbooks so opening a single legacy .xls
                        // file never contaminates subsequent modern .xlsx workbooks in the session.
                        if (!workbookPrefix.EndsWith(".xls]", StringComparison.OrdinalIgnoreCase))
                            _lastKnownUnsupported = true;
                        store.Range[$"A{nextRow}:A{nextRow + chunkCount - 1}"].Clear();
                        if (nextRow == 2)
                        {
                            try { store.Delete(); store = null; } catch { }
                        }
                        throw new InvalidOperationException(UnsupportedMessage);
                    }

                    if (isInvalid)
                        throw new InvalidOperationException("Excel did not create an in-cell image.");

                    WorkbookVerifiedSupported[workbookPrefix] = true;
                    verifiedCapability = true;
                }

                // Write Key & SMILES columns (B:C) in one bulk 2D COM assignment.
                var metaGrid = new object[chunkCount, 2];
                for (int i = 0; i < chunkCount; i++)
                {
                    metaGrid[i, 0] = toInsert[offset + i].Key;
                    metaGrid[i, 1] = toInsert[offset + i].Smiles;
                    RowIndexCache[(workbookPrefix, toInsert[offset + i].Key)] = nextRow + i;
                }
                store.Range[$"B{nextRow}:C{nextRow + chunkCount - 1}"].Value2 = metaGrid;
                nextRow += chunkCount;
            }
        }
        finally
        {
            try
            {
                // Isolate each restoration step and ALWAYS hide __SMILES2IMG before restoring selection
                // so a thrown Select() on a stale shape/range can never leave the cache sheet visible.
                if (previousSheet != null)
                {
                    try { ((dynamic)previousSheet).Activate(); } catch { }
                }
                if (store != null)
                {
                    try { store.Visible = MSExcel.XlSheetVisibility.xlSheetVeryHidden; } catch { }
                }
                if (previousSelection != null)
                {
                    try { ((dynamic)previousSelection).Select(); } catch { }
                }
            }
            finally
            {
                if (hasCalc)
                {
                    try { application.Calculation = prevCalc; } catch { }
                }
                try { application.DisplayAlerts = displayAlerts; } catch { }
                try { application.EnableEvents = enableEvents; } catch { }
                try { application.ScreenUpdating = screenUpdating; } catch { }
            }
        }
    }

    /// <summary>
    /// Safely clears orphaned in-cell images from the active workbook's __SMILES2IMG cache sheet
    /// and triggers a fast batch rebuild for all active 2IMG formulas across all worksheets.
    /// </summary>
    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Reset & Rebuild Image Cache")]
    public static void ResetAndRebuildActiveWorkbook()
    {
        try
        {
            var application = (MSExcel.Application)ExcelDnaUtil.Application;
            if (application.ActiveWorkbook is not MSExcel.Workbook workbook) return;

            var prefix = "[" + workbook.Name + "]";
            var store = workbook.Worksheets.Cast<MSExcel.Worksheet>().FirstOrDefault(s => s.Name == SheetName);
            var screenUpdating = application.ScreenUpdating;
            var enableEvents = application.EnableEvents;
            try
            {
                application.ScreenUpdating = false;
                application.EnableEvents = false;

                if (store != null)
                {
                    var lastRow = ((MSExcel.Range)store.Cells[store.Rows.Count, 2]).End[MSExcel.XlDirection.xlUp].Row;
                    if (lastRow >= 2)
                    {
                        store.Range[$"A2:C{lastRow}"].Clear();
                    }
                    store.Visible = MSExcel.XlSheetVisibility.xlSheetVeryHidden;
                }

                // Evict cached row entries for this workbook.
                foreach (var k in RowIndexCache.Keys.Where(x => string.Equals(x.WorkbookPrefix, prefix, StringComparison.OrdinalIgnoreCase)).ToList())
                    RowIndexCache.TryRemove(k, out _);

                int dirtyCount = 0;
                foreach (MSExcel.Worksheet ws in workbook.Worksheets)
                {
                    if (ws.Name == SheetName) continue;
                    MSExcel.Range? formulaCells = null;
                    try { formulaCells = ws.UsedRange.SpecialCells(MSExcel.XlCellType.xlCellTypeFormulas); } catch { }
                    if (formulaCells == null) continue;

                    foreach (MSExcel.Range area in formulaCells.Areas)
                    {
                        try
                        {
                            var rawFormulas = area.Formula;
                            if (rawFormulas is object[,] fGrid)
                            {
                                int rows = fGrid.GetLength(0);
                                int cols = fGrid.GetLength(1);
                                for (int r = 1; r <= rows; r++)
                                {
                                    for (int c = 1; c <= cols; c++)
                                    {
                                        var f = Convert.ToString(fGrid[r, c]) ?? "";
                                        if (CellImageUpdates.IsNativeImageFormula(f))
                                        {
                                            try { ((MSExcel.Range)area.Cells[r, c]).Dirty(); dirtyCount++; } catch { }
                                        }
                                    }
                                }
                            }
                            else
                            {
                                var f = Convert.ToString(rawFormulas) ?? "";
                                if (CellImageUpdates.IsNativeImageFormula(f))
                                {
                                    area.Dirty();
                                    dirtyCount++;
                                }
                            }
                        }
                        catch { }
                    }
                }

                if (dirtyCount > 0)
                    application.Calculate();

                MoleculeNotification.NotifyInfo("Image Cache",
                    dirtyCount > 0
                        ? $"Cleared unused cache and queued rebuild for {dirtyCount} structure formula(s)."
                        : "Cleared unused image cache.");
            }
            finally
            {
                try { application.EnableEvents = enableEvents; } catch { }
                try { application.ScreenUpdating = screenUpdating; } catch { }
            }
        }
        catch (Exception ex)
        {
            LogDisplay.WriteLine("Reset & Rebuild Image Cache error: " + ex.Message);
            MoleculeNotification.NotifyWarning("Image Cache", "Error resetting image cache: " + ex.Message);
        }
    }

    private static MSExcel.Worksheet GetStore(MSExcel.Workbook workbook)
    {
        var store = workbook.Worksheets.Cast<MSExcel.Worksheet>().FirstOrDefault(sheet => sheet.Name == SheetName);
        if (store != null) return store;
        if (workbook.ProtectStructure)
            throw new InvalidOperationException("Workbook structure is protected; unprotect the workbook to enable in-cell image caching, or use SMILES2IMG.FLOAT.");
        store = (MSExcel.Worksheet)workbook.Worksheets.Add(After: workbook.Worksheets.Item[workbook.Worksheets.Count]);
        store.Name = SheetName;
        store.Cells[1, 1] = "Image";
        store.Cells[1, 2] = "Key";
        store.Cells[1, 3] = "SMILES";
        ((MSExcel.Range)store.Columns[3]).NumberFormat = "@";
        return store;
    }

    private static bool HoldsRichValue(MSExcel.Range cell)
    {
        try { return ((dynamic)cell).HasRichDataType is true; }
        catch { return false; }
    }

    private static string Prefix(ExcelReference caller)
        => PrefixFromSheetId(caller.SheetId);

    internal static string PrefixFromSheetId(IntPtr sheetId)
    {
        var sheet = (string)XlCall.Excel(XlCall.xlSheetNm, new ExcelReference(0, 0, 0, 0, sheetId));
        return ExcelCallerResolver.TryParseWorkbookAndSheet(sheet, out var bookName, out _)
            ? "[" + bookName + "]"
            : "";
    }

    internal static string Key(string smiles, RenderOptions options)
    {
        using var sha = SHA1.Create();
        var hash = sha.ComputeHash(Encoding.UTF8.GetBytes(smiles));
        var prefix = options.ToKeyString();
        var sb = new StringBuilder(prefix.Length + 1 + hash.Length * 2);
        sb.Append(prefix).Append('_');
        foreach (var b in hash)
            sb.Append(b.ToString("X2"));
        return sb.ToString();
    }
}
