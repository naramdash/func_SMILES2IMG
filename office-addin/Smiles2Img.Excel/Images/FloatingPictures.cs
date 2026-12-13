using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;
using ExcelDna.Integration;
using ExcelDna.Logging;
using Microsoft.Office.Core;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel.Images;

// SMILES2IMG.FLOAT places a picture over the formula cell for Excel builds without
// in-cell images (2016/2019/2021). The pictures themselves are the only state:
// Title holds "SMILES2IMG.FLOAT|<cache key>|<aspect ratio>" (it survives copy/paste,
// unlike the shape name), and a picture belongs to the cell under its top-left corner.
// Placement is xlMoveAndSize, so Excel moves/stretches the picture with its cell;
// the aspect ratio is restored on the next recalculation or via the Refit command.
internal static class FloatingPictures
{
    private const string TitleMarker = "SMILES2IMG.FLOAT|";
    private const string NamePrefix = "SMILES2IMG.FLOAT_";
    private const double Padding = 2.0;
    private const int RenderCacheLimit = 1024;
    private static readonly Regex FormulaPattern = new(@"(?:SMILES2IMG|NAME2IMG)\.FLOAT\s*\(", RegexOptions.IgnoreCase | RegexOptions.Compiled);

    // Bounded LRU cache prevents >256-row thrashing while bounding memory.
    private static readonly object RenderCacheLock = new();
    private static readonly Dictionary<string, LinkedListNode<(string Key, byte[] Png)>> RenderCacheMap = new(StringComparer.Ordinal);
    private static readonly LinkedList<(string Key, byte[] Png)> RenderCacheLru = new();

    // Per-sheet anchor index: avoids O(S) full-sheet Shapes COM scans on unrelated cell edits.
    private static readonly Dictionary<string, HashSet<(int Row, int Col)>> SheetAnchorIndex = new(StringComparer.OrdinalIgnoreCase);

    private static MSExcel.Application? events;

    internal static byte[] Render(string key, Func<byte[]> render)
    {
        lock (RenderCacheLock)
        {
            if (RenderCacheMap.TryGetValue(key, out var node))
            {
                if (node != RenderCacheLru.First)
                {
                    RenderCacheLru.Remove(node);
                    RenderCacheLru.AddFirst(node);
                }
                return node.Value.Png;
            }
        }

        var png = render();
        lock (RenderCacheLock)
        {
            if (RenderCacheMap.TryGetValue(key, out var existing))
            {
                existing.Value = (key, png);
                return png;
            }
            if (RenderCacheMap.Count >= RenderCacheLimit && RenderCacheLru.Last != null)
            {
                var oldest = RenderCacheLru.Last;
                RenderCacheLru.RemoveLast();
                RenderCacheMap.Remove(oldest.Value.Key);
            }
            var node = new LinkedListNode<(string, byte[])>((key, png));
            RenderCacheLru.AddFirst(node);
            RenderCacheMap[key] = node;
        }
        return png;
    }

    internal static (double Left, double Top, double Width, double Height) Fit(double left, double top, double width, double height, double aspect)
    {
        if (!(aspect > 0) || double.IsInfinity(aspect)) aspect = 1;
        var w = Math.Max(width - 2 * Padding, 1);
        var h = Math.Max(height - 2 * Padding, 1);
        if (w / h > aspect) w = h * aspect;
        else h = w / aspect;
        return (left + (width - w) / 2, top + (height - h) / 2, w, h);
    }

    internal static double Aspect(byte[] png)
    {
        if (png.Length < 24) return 1;
        uint width = ((uint)png[16] << 24) | ((uint)png[17] << 16) | ((uint)png[18] << 8) | png[19];
        uint height = ((uint)png[20] << 24) | ((uint)png[21] << 16) | ((uint)png[22] << 8) | png[23];
        return width > 0 && height > 0 ? (double)width / height : 1;
    }

    internal static string Title(string key, double aspect) =>
        $"{TitleMarker}{key}|{aspect.ToString("R", CultureInfo.InvariantCulture)}";

    internal static bool TryParseTitle(string? title, out string key, out double aspect)
    {
        key = "";
        aspect = 1;
        if (title == null || !title.StartsWith(TitleMarker, StringComparison.Ordinal)) return false;
        var body = title.Substring(TitleMarker.Length);
        var separator = body.LastIndexOf('|');
        if (separator <= 0) return false;
        key = body.Substring(0, separator);
        if (!double.TryParse(body.Substring(separator + 1), NumberStyles.Float, CultureInfo.InvariantCulture, out aspect) || !(aspect > 0) || double.IsInfinity(aspect))
            aspect = 1;
        return true;
    }

    internal static bool HasFormula(MSExcel.Range cell) =>
        cell.Formula is string formula && formula.TrimStart().StartsWith("=") && FormulaPattern.IsMatch(formula);

    private static string GetSheetKey(MSExcel.Worksheet sheet)
    {
        try
        {
            var wb = sheet.Parent as MSExcel.Workbook;
            return $"{wb?.Name ?? ""}!{sheet.Name}";
        }
        catch
        {
            return sheet.Name;
        }
    }

    private static void RecordAnchor(MSExcel.Worksheet sheet, int row, int col)
    {
        var key = GetSheetKey(sheet);
        if (!SheetAnchorIndex.TryGetValue(key, out var anchors))
            SheetAnchorIndex[key] = anchors = new HashSet<(int, int)>();
        anchors.Add((row, col));
    }

    private static void RemoveAnchor(MSExcel.Worksheet sheet, int row, int col)
    {
        if (SheetAnchorIndex.TryGetValue(GetSheetKey(sheet), out var anchors))
            anchors.Remove((row, col));
    }

    internal static Dictionary<(int Row, int Column), List<MSExcel.Shape>> Index(MSExcel.Worksheet sheet)
    {
        var index = new Dictionary<(int, int), List<MSExcel.Shape>>();
        var anchors = new HashSet<(int, int)>();
        foreach (var shape in Owned(sheet))
        {
            var anchor = Anchor(shape);
            var position = (anchor.Row, anchor.Column);
            if (!index.TryGetValue(position, out var list)) index[position] = list = new List<MSExcel.Shape>();
            list.Add(shape);
            anchors.Add(position);
        }
        SheetAnchorIndex[GetSheetKey(sheet)] = anchors;
        return index;
    }

    internal static void Sync(MSExcel.Worksheet sheet, MSExcel.Range cell, string? key, string? smiles, byte[]? png,
        Dictionary<(int Row, int Column), List<MSExcel.Shape>> index)
    {
        var area = Area(cell);
        var anchor = (MSExcel.Range)area.Cells[1, 1];
        var position = (anchor.Row, anchor.Column);
        if (!index.TryGetValue(position, out var shapes)) index[position] = shapes = new List<MSExcel.Shape>();
        if (!HasFormula(anchor)) key = null;

        MSExcel.Shape? keep = null;
        var keepAspect = 1.0;
        foreach (var shape in shapes.ToArray())
        {
            if (keep == null && key != null && TryParseTitle(shape.Title, out var shapeKey, out var aspect) && shapeKey == key)
            {
                keep = shape;
                keepAspect = aspect;
                continue;
            }
            shape.Delete();
            shapes.Remove(shape);
        }
        if (key == null || png == null)
        {
            if (shapes.Count == 0) RemoveAnchor(sheet, position.Row, position.Column);
            return;
        }

        if (keep != null)
        {
            FitTo(keep, area, keepAspect);
            RecordAnchor(sheet, position.Row, position.Column);
            return;
        }
        var added = Add(sheet, area, key, smiles ?? "", png);
        if (added != null)
        {
            shapes.Add(added);
            RecordAnchor(sheet, position.Row, position.Column);
        }
    }

    internal static void RefitActiveSheet()
    {
        var application = (MSExcel.Application)ExcelDnaUtil.Application;
        if (application.ActiveSheet is not MSExcel.Worksheet sheet) return;
        var screenUpdating = application.ScreenUpdating;
        try
        {
            application.ScreenUpdating = false;
            foreach (var shape in Owned(sheet))
            {
                try
                {
                    TryParseTitle(shape.Title, out _, out var aspect);
                    FitTo(shape, Area(Anchor(shape)), aspect);
                }
                catch { }
            }
        }
        finally { application.ScreenUpdating = screenUpdating; }
    }

    internal static void Attach()
    {
        if (events != null) Detach();
        events = (MSExcel.Application)ExcelDnaUtil.Application;
        events.SheetChange += OnSheetChange;
    }

    internal static void Detach()
    {
        if (events != null)
        {
            try { events.SheetChange -= OnSheetChange; } catch { }
            events = null;
        }
        lock (RenderCacheLock)
        {
            RenderCacheMap.Clear();
            RenderCacheLru.Clear();
        }
        SheetAnchorIndex.Clear();
    }

    private static bool TargetMayOverlapAnchors(MSExcel.Range target, HashSet<(int Row, int Col)> anchors)
    {
        if (anchors.Count == 0) return false;
        try
        {
            foreach (MSExcel.Range area in target.Areas)
            {
                int r1 = area.Row;
                int c1 = area.Column;
                int r2 = r1 + area.Rows.Count - 1;
                int c2 = c1 + area.Columns.Count - 1;
                // O(1) lookup for single-cell edits (99% of user typing).
                if (r1 == r2 && c1 == c2)
                {
                    if (anchors.Contains((r1, c1))) return true;
                    continue;
                }
                foreach (var (ar, ac) in anchors)
                {
                    if (ar >= r1 && ar <= r2 && ac >= c1 && ac <= c2)
                        return true;
                }
            }
        }
        catch
        {
            return true; // fall back safely on COM edge cases
        }
        return false;
    }

    private static void OnSheetChange(object sh, MSExcel.Range target)
    {
        if (!AddIn.IsOpen) return;
        try
        {
            if (sh is not MSExcel.Worksheet sheet || sheet.Shapes.Count == 0 || events == null) return;

            var sheetKey = GetSheetKey(sheet);
            if (!SheetAnchorIndex.TryGetValue(sheetKey, out var anchors))
            {
                // Lazily build anchor map once for pre-existing sheets loaded from disk.
                Index(sheet);
                if (!SheetAnchorIndex.TryGetValue(sheetKey, out anchors))
                    return;
            }

            if (!TargetMayOverlapAnchors(target, anchors))
                return;

            foreach (var shape in Owned(sheet))
            {
                try
                {
                    var area = Area(shape.TopLeftCell);
                    var anchor = (MSExcel.Range)area.Cells[1, 1];
                    if (events.Intersect(area, target) != null && !HasFormula(anchor))
                    {
                        var pos = (anchor.Row, anchor.Column);
                        shape.Delete();
                        anchors.Remove(pos);
                    }
                }
                catch { }
            }
        }
        catch (Exception error)
        {
            LogDisplay.WriteLine("SMILES2IMG.FLOAT cleanup: " + error.Message);
        }
    }

    private static MSExcel.Shape? Add(MSExcel.Worksheet sheet, MSExcel.Range area, string key, string smiles, byte[] png)
    {
        double width = Convert.ToDouble(area.Width), height = Convert.ToDouble(area.Height);
        if (width < 1 || height < 1) return null;
        var aspect = Aspect(png);
        double areaLeft = Convert.ToDouble(area.Left), areaTop = Convert.ToDouble(area.Top);
        var (left, top, w, h) = Fit(areaLeft, areaTop, width, height, aspect);
        var path = Path.Combine(Path.GetTempPath(), "smiles2img-float-" + Guid.NewGuid().ToString("N") + ".png");
        try
        {
            File.WriteAllBytes(path, png);
            var shape = sheet.Shapes.AddPicture(path, MsoTriState.msoFalse, MsoTriState.msoTrue, (float)left, (float)top, (float)w, (float)h);
            shape.Name = NamePrefix + Guid.NewGuid().ToString("N").Substring(0, 12);
            shape.Title = Title(key, aspect);
            shape.AlternativeText = smiles;
            shape.LockAspectRatio = MsoTriState.msoTrue;
            shape.Placement = MSExcel.XlPlacement.xlMoveAndSize;
            return shape;
        }
        finally
        {
            try { File.Delete(path); } catch { }
        }
    }

    private static void FitTo(MSExcel.Shape shape, MSExcel.Range area, double aspect)
    {
        double width = Convert.ToDouble(area.Width), height = Convert.ToDouble(area.Height);
        if (width < 1 || height < 1) return;
        double areaLeft = Convert.ToDouble(area.Left), areaTop = Convert.ToDouble(area.Top);
        var (left, top, w, h) = Fit(areaLeft, areaTop, width, height, aspect);
        if (Math.Abs(shape.Left - left) < 0.5 && Math.Abs(shape.Top - top) < 0.5 &&
            Math.Abs(shape.Width - w) < 0.5 && Math.Abs(shape.Height - h) < 0.5) return;
        shape.LockAspectRatio = MsoTriState.msoFalse;
        shape.Width = (float)w;
        shape.Height = (float)h;
        shape.Left = (float)left;
        shape.Top = (float)top;
        shape.LockAspectRatio = MsoTriState.msoTrue;
    }

    private static List<MSExcel.Shape> Owned(MSExcel.Worksheet sheet)
    {
        var owned = new List<MSExcel.Shape>();
        foreach (MSExcel.Shape shape in sheet.Shapes)
        {
            string? title;
            try { title = shape.Title; }
            catch { continue; }
            if (title != null && title.StartsWith(TitleMarker, StringComparison.Ordinal)) owned.Add(shape);
        }
        return owned;
    }

    private static MSExcel.Range Anchor(MSExcel.Shape shape) => (MSExcel.Range)Area(shape.TopLeftCell).Cells[1, 1];

    private static MSExcel.Range Area(MSExcel.Range cell) => cell.MergeCells is true ? cell.MergeArea : cell;
}
