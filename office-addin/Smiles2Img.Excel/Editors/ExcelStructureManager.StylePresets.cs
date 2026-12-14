using System;
using System.Collections.Generic;
using ExcelDna.Integration;
using Smiles2Img.Excel.Formulas;
using Smiles2Img.Excel.Images;
using Smiles2Img.Office;
using Smiles2Img.UI;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel.Editors;

public static partial class ExcelStructureManager
{
    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Style Editor (Live Preview)...")]
    public static void OpenStyleEditorCommand()
    {
        try
        {
            var app = (MSExcel.Application)ExcelDnaUtil.Application;
            if (app.ActiveSheet is not MSExcel.Worksheet sheet)
            {
                DialogHelper.ShowInfo("No active Excel worksheet found.", ExcelDnaUtil.WindowHandle);
                return;
            }

            var selectedShapes = GetSelectedShapes(app);
            var selected2DShapes = new List<MSExcel.Shape>();
            foreach (var sh in selectedShapes)
            {
                string? st = null, alt = null;
                try { st = sh.Title; } catch { }
                try { alt = sh.AlternativeText; } catch { }
                if (!string.IsNullOrEmpty(st) && FloatingPictures.TryParseTitle(st, out _, out _))
                    continue;
                if (StructureMetadata.IsMolstar(alt, st))
                    continue;
                if (!string.IsNullOrEmpty(ExtractStructure(sh)))
                    selected2DShapes.Add(sh);
            }

            bool hasMultiCellSelection = false;
            int selectedFormulaCount = 0;
            string? previewStructure = null;
            string? initialStyle = null;
            string? initialHl = null;
            bool hasSelectionTarget = false;

            if (selected2DShapes.Count > 0)
            {
                var firstShape = selected2DShapes[0];
                hasSelectionTarget = true;
                previewStructure = ExtractStructure(firstShape);
                string? st = null, alt = null;
                try { st = firstShape.Title; } catch { }
                try { alt = firstShape.AlternativeText; } catch { }
                initialStyle = StructureMetadata.ExtractStyle(st, alt);
                initialHl = StructureMetadata.ExtractHighlight(st, alt);
            }
            else if (app.Selection is MSExcel.Range selRange)
            {
                hasMultiCellSelection = IsMultiCellRange(selRange);
                if (app.ActiveCell is MSExcel.Range activeCell)
                {
                    string f = Convert.ToString((object?)activeCell.Formula) ?? "";
                    if (ExcelFormulaRewriter.TryExtractTopLevelArgs(f, out _, out _, out _, out _))
                    {
                        hasSelectionTarget = true;
                        selectedFormulaCount = 1;
                        previewStructure = ExtractSmilesFromCell(activeCell, allowPlainTextNameLookup: false, resolvePubChem: false);
                        if (TryExtractCellStyleAndHighlight(sheet, activeCell, out var st, out var hl, allowEvaluation: false))
                        {
                            initialStyle = st;
                            initialHl = hl;
                        }
                    }
                }

                if (hasMultiCellSelection)
                {
                    try
                    {
                        var inter = app.Intersect(selRange, sheet.UsedRange);
                        if (inter != null)
                        {
                            MSExcel.Range? fCells = null;
                            try { fCells = inter.SpecialCells(MSExcel.XlCellType.xlCellTypeFormulas); } catch { }
                            if (fCells != null)
                            {
                                selectedFormulaCount = 0;
                                foreach (MSExcel.Range area in fCells.Areas)
                                {
                                    var rawFormulas = area.Formula;
                                    if (rawFormulas is object[,] fGrid)
                                    {
                                        int rows = fGrid.GetLength(0);
                                        int cols = fGrid.GetLength(1);
                                        for (int r = 1; r <= rows; r++)
                                        {
                                            for (int col = 1; col <= cols; col++)
                                            {
                                                string cf = Convert.ToString(fGrid[r, col]) ?? "";
                                                if (!ExcelFormulaRewriter.TryExtractTopLevelArgs(cf, out _, out _, out _, out _))
                                                    continue;
                                                selectedFormulaCount++;
                                                if (previewStructure == null)
                                                {
                                                    var cellObj = (MSExcel.Range)area.Cells[r, col];
                                                    previewStructure = ExtractSmilesFromCell(cellObj, allowPlainTextNameLookup: false, resolvePubChem: false);
                                                    if (TryExtractCellStyleAndHighlight(sheet, cellObj, out var st, out var hl, allowEvaluation: false))
                                                    {
                                                        initialStyle = st;
                                                        initialHl = hl;
                                                    }
                                                }
                                            }
                                        }
                                    }
                                    else
                                    {
                                        string cf = Convert.ToString(rawFormulas) ?? "";
                                        if (ExcelFormulaRewriter.TryExtractTopLevelArgs(cf, out _, out _, out _, out _))
                                        {
                                            selectedFormulaCount++;
                                            if (previewStructure == null)
                                            {
                                                previewStructure = ExtractSmilesFromCell(area, allowPlainTextNameLookup: false, resolvePubChem: false);
                                                if (TryExtractCellStyleAndHighlight(sheet, area, out var st, out var hl, allowEvaluation: false))
                                                {
                                                    initialStyle = st;
                                                    initialHl = hl;
                                                }
                                            }
                                        }
                                    }
                                }
                                hasSelectionTarget = selectedFormulaCount > 0;
                            }
                        }
                    }
                    catch { }
                }
            }

            if (previewStructure == null)
            {
                try
                {
                    MSExcel.Range? allFormulas = null;
                    try { allFormulas = sheet.UsedRange?.SpecialCells(MSExcel.XlCellType.xlCellTypeFormulas); } catch { }
                    if (allFormulas != null)
                    {
                        foreach (MSExcel.Range area in allFormulas.Areas)
                        {
                            var rawFormulas = area.Formula;
                            if (rawFormulas is object[,] fGrid)
                            {
                                int rows = fGrid.GetLength(0);
                                int cols = fGrid.GetLength(1);
                                for (int r = 1; r <= rows && previewStructure == null; r++)
                                {
                                    for (int col = 1; col <= cols && previewStructure == null; col++)
                                    {
                                        string cf = Convert.ToString(fGrid[r, col]) ?? "";
                                        if (!ExcelFormulaRewriter.TryExtractTopLevelArgs(cf, out _, out _, out _, out _))
                                            continue;
                                        var cellObj = (MSExcel.Range)area.Cells[r, col];
                                        previewStructure = ExtractSmilesFromCell(cellObj, allowPlainTextNameLookup: false, resolvePubChem: false);
                                        if (initialStyle == null && TryExtractCellStyleAndHighlight(sheet, cellObj, out var st, out var hl, allowEvaluation: false))
                                        {
                                            initialStyle = st;
                                            initialHl = hl;
                                        }
                                    }
                                }
                            }
                            else
                            {
                                string cf = Convert.ToString(rawFormulas) ?? "";
                                if (ExcelFormulaRewriter.TryExtractTopLevelArgs(cf, out _, out _, out _, out _))
                                {
                                    previewStructure = ExtractSmilesFromCell(area, allowPlainTextNameLookup: false, resolvePubChem: false);
                                    if (initialStyle == null && TryExtractCellStyleAndHighlight(sheet, area, out var st, out var hl, allowEvaluation: false))
                                    {
                                        initialStyle = st;
                                        initialHl = hl;
                                    }
                                }
                            }
                            if (previewStructure != null) break;
                        }
                    }
                }
                catch { }
            }

            if (previewStructure == null)
            {
                try
                {
                    foreach (MSExcel.Shape shapeItem in sheet.Shapes)
                    {
                        string? st = null, alt = null;
                        try { st = shapeItem.Title; } catch { }
                        try { alt = shapeItem.AlternativeText; } catch { }
                        if (!string.IsNullOrEmpty(st) && FloatingPictures.TryParseTitle(st, out _, out _))
                            continue;
                        if (StructureMetadata.IsMolstar(alt, st))
                            continue;

                        var raw = ExtractStructure(shapeItem);
                        if (!string.IsNullOrEmpty(raw))
                        {
                            previewStructure = raw;
                            initialStyle = StructureMetadata.ExtractStyle(st, alt);
                            initialHl = StructureMetadata.ExtractHighlight(st, alt);
                            break;
                        }
                    }
                }
                catch { }
            }

            string selLabel = selected2DShapes.Count > 0
                ? (selected2DShapes.Count > 1 ? $"Selected shapes ({selected2DShapes.Count})" : "Selected shape (1)")
                : (selectedFormulaCount > 1 ? $"Selected cells ({selectedFormulaCount} formulas)" : "Selected formula cell (1)");

            var req = new StyleEditorRequest
            {
                HostApp = "Excel",
                PreviewStructure = previewStructure,
                InitialStyle = initialStyle,
                InitialHighlight = initialHl,
                HasSelection = hasSelectionTarget,
                IsMultiSelection = selected2DShapes.Count > 1 || (selected2DShapes.Count == 0 && (hasMultiCellSelection || selectedFormulaCount > 1)),
                SelectionScopeLabel = selLabel,
                AllScopeLabel = $"Entire active sheet ({sheet.Name})",
                DefaultApplyToAll = !hasSelectionTarget
            };

            var res = StyleEditorDialog.ShowModal(req, ExcelDnaUtil.WindowHandle);
            if (res == null) return;

            ApplyStyleEditorResult(app, res);
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("Error opening Style Editor:\n" + ex.Message, ExcelDnaUtil.WindowHandle);
        }
    }

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Style Presets: Standard Color")]
    public static void StylePresetStandardCommand()
        => ApplyStylePreset(StylePresets.StandardColor);

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Style Presets: ACS Journal (1996 B&W)")]
    public static void StylePresetAcsCommand()
        => ApplyStylePreset(StylePresets.Acs);

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Style Presets: ACS Journal (1996 Color)")]
    public static void StylePresetAcsColorCommand()
        => ApplyStylePreset(StylePresets.AcsColor);

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Style Presets: Patent (Bold B&W)")]
    public static void StylePresetPatentCommand()
        => ApplyStylePreset(StylePresets.Patent);

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Style Presets: Textbook (All-C Color)")]
    public static void StylePresetTextbookCommand()
        => ApplyStylePreset(StylePresets.Textbook);

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Style Presets: Exam / Expanded (Full H B&W)")]
    public static void StylePresetExpandedCommand()
        => ApplyStylePreset(StylePresets.Expanded);

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Style Presets: Presentation (Bold Color)")]
    public static void StylePresetSlideCommand()
        => ApplyStylePreset(StylePresets.Slide);

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Style Presets: Dark Slide (Pure White)")]
    public static void StylePresetDarkMonoCommand()
        => ApplyStylePreset(StylePresets.DarkMono);

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Style Presets: Dark Slide (Pastel Color)")]
    public static void StylePresetDarkCommand()
        => ApplyStylePreset(StylePresets.Dark);

    public static int ApplyStylePreset(StylePreset preset)
        => ApplyStylePreset(preset.Style, preset.Label);

    public static int ApplyStylePreset(string style, string presetLabel = "Preset")
    {
        var app = (MSExcel.Application)ExcelDnaUtil.Application;
        return ExecuteExcelStyleUpdate(
            app,
            presetLabel,
            mergeMode: StyleMergeMode.QuickPreset,
            targetStyle: style,
            highlightOverride: null,
            forceAll: false,
            rewriteFormula: (string f, out string rewritten) => ExcelFormulaRewriter.TryRewriteImageStyle(f, style, out rewritten));
    }

    private static int ApplyStyleEditorResult(MSExcel.Application app, StyleEditorResult res)
    {
        var mergeMode = res.PreservePerItemGeometry
            ? StyleMergeMode.PreservePerItemGeometry
            : StyleMergeMode.OverwriteAll;
        var label = string.IsNullOrWhiteSpace(res.Style) ? "Standard Color" : res.Style;
        bool keepDynamicHl = !res.HighlightModified;

        FormulaRewriteCallback rewriter = res.PreservePerItemGeometry
            ? (string f, out string rewritten) => ExcelFormulaRewriter.RewriteForBatchEditor(f, res.Style, out rewritten)
            : (string f, out string rewritten) => ExcelFormulaRewriter.RewriteForSingleCellEditor(f, res.Style, res.Highlight, keepDynamicHl, out rewritten);

        return ExecuteExcelStyleUpdate(
            app,
            label,
            mergeMode,
            targetStyle: res.Style,
            highlightOverride: res.Highlight,
            forceAll: res.ApplyToAll,
            rewriteFormula: rewriter);
    }

    private delegate FormulaRewriteStatus FormulaRewriteCallback(string formula, out string rewritten);

    private static int ExecuteExcelStyleUpdate(
        MSExcel.Application app,
        string presetLabel,
        StyleMergeMode mergeMode,
        string targetStyle,
        string? highlightOverride,
        bool forceAll,
        FormulaRewriteCallback rewriteFormula)
    {
        int updated = 0;
        int formulasUpdated = 0;
        int skippedComposite = 0;
        try
        {
            if (app.ActiveSheet is not MSExcel.Worksheet sheet) return 0;

            var selectedShapes = forceAll ? new List<MSExcel.Shape>() : GetSelectedShapes(app);
            bool hasSelectedShapes = selectedShapes.Count > 0;
            bool hasMultiCellSelection = false;

            var prevScreen = app.ScreenUpdating;
            var prevEvents = app.EnableEvents;
            var prevCalc = MSExcel.XlCalculation.xlCalculationAutomatic;
            bool hasCalc = false;
            try { prevCalc = app.Calculation; hasCalc = true; } catch { }

            try
            {
                app.ScreenUpdating = false;
                app.EnableEvents = false;
                if (hasCalc)
                {
                    try { app.Calculation = MSExcel.XlCalculation.xlCalculationManual; } catch { }
                }

                if (!hasSelectedShapes)
                {
                    var scanRange = ResolveFormulaScanRange(app, sheet, forceAll, mergeMode, out hasMultiCellSelection);
                    if (scanRange != null)
                        RewriteFormulaRange(scanRange, rewriteFormula, ref updated, ref formulasUpdated, ref skippedComposite);
                }

                bool shouldUpdateShapes = hasSelectedShapes || forceAll || (mergeMode == StyleMergeMode.QuickPreset && !hasMultiCellSelection);
                if (shouldUpdateShapes)
                {
                    var batch = new StyleBatchRenderer(targetStyle, highlightOverride, mergeMode);
                    RestyleWorksheetShapes(sheet, selectedShapes, batch, ref updated);
                }
            }
            finally
            {
                if (hasCalc)
                {
                    try { app.Calculation = prevCalc; } catch { }
                }
                try { app.EnableEvents = prevEvents; } catch { }
                try { app.ScreenUpdating = prevScreen; } catch { }
                if (formulasUpdated > 0)
                {
                    try { sheet.Calculate(); } catch { }
                }
            }

            if (updated > 0 && skippedComposite > 0)
                MoleculeNotification.NotifyInfo(StylePresets.NotificationTitle, $"Updated {updated} structure(s) to {presetLabel} (skipped {skippedComposite} composite formula(s))");
            else if (updated > 0)
                MoleculeNotification.NotifyInfo(StylePresets.NotificationTitle, $"Updated {updated} structure(s) to {presetLabel}");
            else if (skippedComposite > 0)
                MoleculeNotification.NotifyWarning(StylePresets.NotificationTitle, $"Skipped {skippedComposite} composite formula(s); apply style to standalone image formulas or shapes.");
            else
                MoleculeNotification.NotifyWarning(StylePresets.NotificationTitle, "No SMILES structures found on the active sheet.");
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning(StylePresets.NotificationTitle, "Error applying style preset: " + ex.Message);
        }
        return updated;
    }

    private static MSExcel.Range? ResolveFormulaScanRange(
        MSExcel.Application app,
        MSExcel.Worksheet sheet,
        bool forceAll,
        StyleMergeMode mergeMode,
        out bool hasMultiCellSelection)
    {
        hasMultiCellSelection = false;
        var used = sheet.UsedRange;
        if (forceAll) return used;

        try
        {
            if (app.Selection is MSExcel.Range selRange && used != null)
            {
                double selCount = Convert.ToDouble((object?)selRange.CountLarge);
                if (selCount > 1)
                {
                    hasMultiCellSelection = true;
                    return app.Intersect(selRange, used);
                }
                if (mergeMode != StyleMergeMode.QuickPreset)
                {
                    // Single-cell Style Editor selection targets that exact active cell.
                    return selRange;
                }
            }
        }
        catch { }

        return used;
    }

    private static void RewriteFormulaRange(
        MSExcel.Range scanRange,
        FormulaRewriteCallback rewriteFormula,
        ref int updated,
        ref int formulasUpdated,
        ref int skippedComposite)
    {
        int localUpdated = updated;
        int localFormulasUpdated = formulasUpdated;
        int localSkipped = skippedComposite;

        void RewriteSingleCell(MSExcel.Range cell)
        {
            string formula = Convert.ToString((object?)cell.Formula) ?? "";
            if (string.IsNullOrEmpty(formula) || !formula.StartsWith("=", StringComparison.Ordinal))
                return;

            var status = rewriteFormula(formula, out var rewritten);
            if (status == FormulaRewriteStatus.Updated)
            {
                cell.Formula = rewritten;
                localUpdated++;
                localFormulasUpdated++;
            }
            else if (status == FormulaRewriteStatus.SkippedComposite)
            {
                localSkipped++;
            }
        }

        if (Convert.ToDouble((object?)scanRange.CountLarge) == 1)
        {
            try { RewriteSingleCell(scanRange); } catch { }
        }
        else
        {
            MSExcel.Range? formulaCells = null;
            try { formulaCells = scanRange.SpecialCells(MSExcel.XlCellType.xlCellTypeFormulas); }
            catch { }

            if (formulaCells != null)
            {
                foreach (MSExcel.Range area in formulaCells.Areas)
                {
                    try
                    {
                        if (Convert.ToDouble((object?)area.CountLarge) == 1)
                        {
                            RewriteSingleCell(area);
                            continue;
                        }

                        // Bulk 2D read/write eliminates per-cell COM round-trips on large formula tables.
                        if (area.Formula is object[,] grid)
                        {
                            int rows = grid.GetLength(0);
                            int cols = grid.GetLength(1);
                            bool areaChanged = false;
                            for (int r = 1; r <= rows; r++)
                            {
                                for (int c = 1; c <= cols; c++)
                                {
                                    if (grid[r, c] is string f && f.StartsWith("=", StringComparison.Ordinal))
                                    {
                                        var status = rewriteFormula(f, out var rewritten);
                                        if (status == FormulaRewriteStatus.Updated)
                                        {
                                            grid[r, c] = rewritten;
                                            localUpdated++;
                                            localFormulasUpdated++;
                                            areaChanged = true;
                                        }
                                        else if (status == FormulaRewriteStatus.SkippedComposite)
                                        {
                                            localSkipped++;
                                        }
                                    }
                                }
                            }
                            if (areaChanged)
                                area.Formula = grid;
                        }
                    }
                    catch
                    {
                        foreach (MSExcel.Range cell in area.Cells)
                        {
                            try { RewriteSingleCell(cell); } catch { }
                        }
                    }
                }
            }
        }

        updated = localUpdated;
        formulasUpdated = localFormulasUpdated;
        skippedComposite = localSkipped;
    }

    private static void RestyleWorksheetShapes(
        MSExcel.Worksheet sheet,
        List<MSExcel.Shape> selectedShapes,
        StyleBatchRenderer batch,
        ref int updated)
    {
        try
        {
            var shapesToUpdate = new List<(MSExcel.Shape Shape, string RawStructure, string? ExistingStyle, string? ExistingHl)>();
            var candidates = new List<MSExcel.Shape>();
            if (selectedShapes.Count > 0)
                candidates.AddRange(selectedShapes);
            else
                foreach (MSExcel.Shape shapeItem in sheet.Shapes) candidates.Add(shapeItem);

            foreach (var s in candidates)
            {
                string? title = null, alt = null;
                try { title = s.Title; } catch { }
                try { alt = s.AlternativeText; } catch { }
                if (!string.IsNullOrEmpty(title) && FloatingPictures.TryParseTitle(title, out _, out _))
                    continue;
                if (StructureMetadata.IsMolstar(alt, title))
                    continue;

                var raw = ExtractStructure(s);
                if (!string.IsNullOrEmpty(raw))
                    shapesToUpdate.Add((s, raw!, StructureMetadata.ExtractStyle(title, alt), StructureMetadata.ExtractHighlight(title, alt)));
            }

            foreach (var (s, raw, existingStyle, existingHl) in shapesToUpdate)
            {
                if (!batch.TryRender(raw, existingStyle, existingHl, out var rendered))
                    continue;
                ReplaceShape(s, rendered.Ket, rendered.Smiles, rendered.PngBytes, selectNew: false, style: rendered.MinimalStyle, highlight: rendered.EffectiveHighlight);
                updated++;
            }
        }
        catch { }
    }
}
