using System;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Logging;
using Smiles2Img.Rendering;
using Smiles2Img.Network;
using Smiles2Img.UI;
using Smiles2Img.Office;
using Smiles2Img.Excel.Formulas;
using Smiles2Img.Excel.Images;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel.Editors;

/// <summary>
/// Manages Excel event hooks and ribbon/context-menu commands
/// for the embedded EPAM Ketcher molecular editor.
/// </summary>
public static partial class KetcherEditor
{
    private static ThreadMouseDoubleClickHook? mouseHook;
    private static bool isEditing;
    private static MSExcel.Application? events;

    internal static void Attach()
    {
        try
        {
            events = (MSExcel.Application)ExcelDnaUtil.Application;
            events.SheetBeforeDoubleClick += OnSheetBeforeDoubleClick;
            mouseHook = new ThreadMouseDoubleClickHook(TryHandleMouseDoubleClick, "EXCEL7");
        }
        catch (Exception ex)
        {
            LogDisplay.WriteLine("Ketcher attach failed: " + ex.Message);
        }
    }

    internal static void Detach()
    {
        try
        {
            mouseHook?.Dispose();
            mouseHook = null;

            if (events != null)
            {
                events.SheetBeforeDoubleClick -= OnSheetBeforeDoubleClick;
                events = null;
            }
        }
        catch { }
    }

    private static bool TryHandleMouseDoubleClick()
    {
        var app = events;
        if (isEditing || app == null) return false;
        try
        {
            var targetShape = GetSelectedShape(app);
            // Zero-Indigo fast metadata check inside Win32 mouse hook callback; full Indigo validation runs in QueueAsMacro.
            if (targetShape != null && HasStructureMetadataFast(targetShape))
            {
                isEditing = true;
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try { EditShape(app, targetShape); }
                    finally { isEditing = false; }
                });
                return true;
            }
        }
        catch { }
        return false;
    }

    public enum StructureFormatPreference
    {
        Auto = 0,
        Smiles = 1,
        InChI = 2
    }

    [ExcelCommand(MenuName = "SMILES2IMG", MenuText = "Insert/Edit Structure (SMILES2IMG)")]
    public static void OpenKetcherCommand() => OpenKetcherWithPreference(StructureFormatPreference.Smiles);

    [ExcelCommand(MenuName = "SMILES2IMG", MenuText = "Insert/Edit Structure (INCHI2IMG)")]
    public static void OpenKetcherInchiCommand() => OpenKetcherWithPreference(StructureFormatPreference.InChI);

    private static void OpenKetcherWithPreference(StructureFormatPreference preference)
    {
        try
        {
            var app = (MSExcel.Application)ExcelDnaUtil.Application;
            var targetShape = GetSelectedShape(app);
            if (targetShape != null && !string.IsNullOrEmpty(ExtractStructure(targetShape)))
            {
                EditShape(app, targetShape);
                return;
            }

            if (app.ActiveCell is not MSExcel.Range activeCell) return;
            var sheet = (MSExcel.Worksheet)app.ActiveSheet;
            OpenEditor(sheet, activeCell.Address, preference);
        }
        catch (Exception ex)
        {
            LogDisplay.WriteLine("Ketcher command error: " + ex.Message);
        }
    }

    [ExcelCommand(MenuName = "SMILES2IMG", MenuText = "Edit Structure")]
    public static void EditSelectedMoleculeCommand()
    {
        try
        {
            var app = (MSExcel.Application)ExcelDnaUtil.Application;
            EditSelectedMolecule(app);
        }
        catch (Exception ex)
        {
            LogDisplay.WriteLine("Ketcher edit error: " + ex.Message);
        }
    }

    [ExcelCommand(MenuName = "SMILES2IMG", MenuText = "Copy SMILES")]
    public static void CopySelectedMoleculeSmilesCommand()
    {
        try
        {
            var app = (MSExcel.Application)ExcelDnaUtil.Application;
            var targetShape = GetSelectedShape(app);
            string? smiles = targetShape != null
                ? ExtractSmiles(targetShape)
                : (app.ActiveCell is MSExcel.Range cell ? ExtractSmilesFromCell(cell) : null);

            MoleculeActionHelper.CopySmiles(smiles, "No SMILES structure found in selected cell or object.");
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning("SMILES", "Error copying SMILES: " + ex.Message);
        }
    }

    [ExcelCommand(MenuName = "SMILES2IMG", MenuText = "Copy InChI")]
    public static void CopySelectedMoleculeInchiCommand()
    {
        try
        {
            var app = (MSExcel.Application)ExcelDnaUtil.Application;
            var targetShape = GetSelectedShape(app);
            string? targetData = targetShape != null
                ? (ExtractSmiles(targetShape) ?? ExtractStructure(targetShape))
                : (app.ActiveCell is MSExcel.Range cell ? (ExtractSmilesFromCell(cell) ?? ExtractKetFromCell(cell)) : null);

            MoleculeActionHelper.CopyInchi(targetData, "Could not generate InChI from selected cell or object.");
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning("InChI", "Error copying InChI: " + ex.Message);
        }
    }

    [ExcelCommand(MenuName = "SMILES2IMG", MenuText = "Copy ChemDraw XML (CDXML)")]
    public static void CopySelectedMoleculeCdxmlCommand()
    {
        try
        {
            var app = (MSExcel.Application)ExcelDnaUtil.Application;
            var targetShape = GetSelectedShape(app);
            string? targetData = targetShape != null
                ? (ExtractStructure(targetShape) ?? ExtractSmiles(targetShape))
                : (app.ActiveCell is MSExcel.Range cell ? (ExtractSmilesFromCell(cell) ?? ExtractKetFromCell(cell)) : null);

            MoleculeActionHelper.CopyCdxml(targetData, "Could not generate ChemDraw XML (CDXML) from the selected cell or object.");
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning("ChemDraw XML (CDXML)", "Error copying CDXML: " + ex.Message);
        }
    }

    [ExcelCommand(MenuName = "SMILES2IMG", MenuText = "Copy Canvas Data (KET)")]
    public static void CopySelectedMoleculeKetCommand()
    {
        try
        {
            var app = (MSExcel.Application)ExcelDnaUtil.Application;
            var targetShape = GetSelectedShape(app);
            if (targetShape != null)
            {
                MoleculeActionHelper.CopyKet(ExtractStructure(targetShape), "No canvas structure found in selected cell or object.");
            }
            else if (app.ActiveCell is MSExcel.Range cell)
            {
                var ket = ExtractKetFromCell(cell);
                if (!string.IsNullOrEmpty(ket))
                    MoleculeActionHelper.CopyKet(ket, "No canvas structure found in selected cell or object.", alreadyKet: true);
                else
                    MoleculeActionHelper.CopyKet(ExtractSmilesFromCell(cell), "No canvas structure found in selected cell or object.");
            }
            else
            {
                MoleculeNotification.NotifyWarning("Canvas Data (KET)", "No canvas structure found in selected cell or object.");
            }
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning("Canvas Data (KET)", "Error copying canvas data: " + ex.Message);
        }
    }

    public static MoleculeInfo? GetSelectedMoleculeInfo(MSExcel.Application app, bool resolvePubChem = false)
    {
        var targetShape = GetSelectedShape(app);
        string? targetData = null;

        if (targetShape != null)
        {
            var molstarInfo = MoleculeActionHelper.TryResolveMolstarInfo(targetShape.AlternativeText, targetShape.Title, resolvePubChem);
            if (molstarInfo != null) return molstarInfo;
            targetData = ExtractSmiles(targetShape) ?? ExtractStructure(targetShape);
        }
        else
        {
            MSExcel.Range? cell = null;
            try { cell = app.ActiveCell as MSExcel.Range; } catch { }
            if (cell == null)
            {
                try { cell = app.Selection as MSExcel.Range; } catch { }
            }
            if (cell != null)
            {
                if (IsMultiCellRange(cell))
                {
                    try { cell = (MSExcel.Range)cell.Cells[1, 1]; } catch { }
                }
                targetData = ExtractSmilesFromCell(cell) ?? ExtractKetFromCell(cell);
            }
        }

        return string.IsNullOrEmpty(targetData) ? null : MoleculeRenderer.TryGetMoleculeInfo(targetData, resolvePubChem);
    }

    private static MoleculeInfo? GetExcelMoleculeInfo(bool resolvePubChem) =>
        GetSelectedMoleculeInfo((MSExcel.Application)ExcelDnaUtil.Application, resolvePubChem);

    [ExcelCommand(MenuName = "SMILES2IMG", MenuText = "Copy Substance Name")]
    public static void CopySelectedSubstanceNameCommand() =>
        MoleculeActionHelper.CopySubstanceName(GetExcelMoleculeInfo, "Could not resolve substance name from selected cell or object.");

    [ExcelCommand(MenuName = "SMILES2IMG", MenuText = "Copy Chemical Formula")]
    public static void CopySelectedFormulaCommand() =>
        MoleculeActionHelper.CopyFormula(GetExcelMoleculeInfo, "Could not compute chemical formula from selected cell or object.", copiedTitle: "Formula");

    [ExcelCommand(MenuName = "SMILES2IMG", MenuText = "Copy Molecular Weight")]
    public static void CopySelectedMolecularWeightCommand() =>
        MoleculeActionHelper.CopyMolecularWeight(GetExcelMoleculeInfo, "Could not compute molecular weight from selected cell or object.");

    [ExcelCommand(MenuName = "SMILES2IMG", MenuText = "Copy InChIKey")]
    public static void CopySelectedInchiKeyCommand() =>
        MoleculeActionHelper.CopyInchiKey(GetExcelMoleculeInfo, "Could not generate InChIKey from selected cell or object.");

    [ExcelCommand(Name = "CopySelectedAllSummaryCommand", MenuName = "SMILES2IMG", MenuText = "Copy All Summary")]
    public static void CopySelectedAllSummaryCommand() =>
        MoleculeActionHelper.CopySummary(GetExcelMoleculeInfo, MoleculeSummaryFormat.ExcelTsvWithHeader, "Molecule Info", "Copied summary", "Could not retrieve molecule info from selected cell or object.", "molecule summary");

    [ExcelCommand(Name = "CopySelectedTsvRowCommand", MenuName = "SMILES2IMG", MenuText = "Copy as Excel Row (TSV Columns)")]
    public static void CopySelectedTsvRowCommand() =>
        MoleculeActionHelper.CopySummary(GetExcelMoleculeInfo, MoleculeSummaryFormat.ExcelTsvRow, "Excel Row (TSV)", "Copied row", "Could not retrieve molecule info from selected cell or object.", "TSV row");

    [ExcelCommand(Name = "CopySelectedMultiLineCommand", MenuName = "SMILES2IMG", MenuText = "Copy as Multi-Line List")]
    public static void CopySelectedMultiLineCommand() =>
        MoleculeActionHelper.CopySummary(GetExcelMoleculeInfo, MoleculeSummaryFormat.MultiLine, "Multi-Line List", "Copied list", "Could not retrieve molecule info from selected cell or object.", "multi-line list");

    [ExcelCommand(Name = "CopySelectedMarkdownCommand", MenuName = "SMILES2IMG", MenuText = "Copy as Markdown Table")]
    public static void CopySelectedMarkdownCommand() =>
        MoleculeActionHelper.CopySummary(GetExcelMoleculeInfo, MoleculeSummaryFormat.MarkdownTable, "Markdown Table", "Copied table", "Could not retrieve molecule info from selected cell or object.", "markdown table");

    [ExcelCommand(MenuName = "SMILES2IMG", MenuText = "Molecule Info (Name, MW & Formula)...")]
    public static void CopySelectedMoleculeInfoCommand() =>
        MoleculeActionHelper.ShowMoleculeInfoDialog(
            GetExcelMoleculeInfo,
            ExcelDnaUtil.WindowHandle,
            "Cannot retrieve formula/molecular weight for the selected cell or image.\nPlease select a molecular structure cell or image.");

    [ExcelCommand(MenuName = "SMILES2IMG", MenuText = "Paste Structure")]
    public static void QuickInsertCommand()
    {
        try
        {
            var app = (MSExcel.Application)ExcelDnaUtil.Application;
            if (app.ActiveSheet is not MSExcel.Worksheet sheet) return;

            // 1. Multi-cell 1-column batch formula conversion (e.g. selecting A2:A20 plain-text SMILES/InChI/KET/Names -> writes formulas into empty B2:B20)
            if (TryBatchConvertSelectedColumn(app, sheet))
                return;

            // 2. Selection-first parity (matches Word & PowerPoint): check single active cell plain text before clipboard
            QuickInsertResolution? resolution = null;
            string? offlineBlockedCandidate = null;
            if (app.ActiveCell is MSExcel.Range activeCell)
            {
                string cellFormula = Convert.ToString((object?)activeCell.Formula) ?? "";
                string cellVal = Convert.ToString((object?)activeCell.Value2)?.Trim() ?? "";
                if (!cellFormula.StartsWith("=", StringComparison.Ordinal) && !string.IsNullOrEmpty(cellVal))
                {
                    if (MoleculeActionHelper.TryResolveQuickInsertInput(cellVal, RenderOptions.Default, out var cellResolution, out var cellBlocked) &&
                        cellResolution != null)
                    {
                        if (!MoleculeActionHelper.ConfirmQuickInsertIfNeeded(cellResolution, ExcelDnaUtil.WindowHandle))
                            return;
                        resolution = cellResolution;
                    }
                    else if (cellBlocked)
                    {
                        offlineBlockedCandidate = cellVal;
                    }
                }
            }

            // 3. Fallback to clipboard text when active cell is empty or not a structure
            if (resolution == null)
            {
                string? rawInput = SafeClipboard.ContainsText() ? SafeClipboard.GetText()?.Trim() : null;
                if (!string.IsNullOrEmpty(rawInput))
                {
                    if (MoleculeActionHelper.TryResolveQuickInsertInput(rawInput, RenderOptions.Default, out var clipResolution, out var clipBlocked) &&
                        clipResolution != null)
                    {
                        if (!MoleculeActionHelper.ConfirmQuickInsertIfNeeded(clipResolution, ExcelDnaUtil.WindowHandle))
                            return;
                        resolution = clipResolution;
                    }
                    else if (clipBlocked && offlineBlockedCandidate == null)
                    {
                        offlineBlockedCandidate = rawInput;
                    }
                }
            }

            if (resolution == null && !string.IsNullOrEmpty(offlineBlockedCandidate))
            {
                if (!MoleculeActionHelper.TryHandleQuickInsertOfflineBlocked(
                        offlineBlockedCandidate!, RenderOptions.Default, ExcelDnaUtil.WindowHandle, out var retryResolution) ||
                    retryResolution == null)
                {
                    return;
                }
                if (!MoleculeActionHelper.ConfirmQuickInsertIfNeeded(retryResolution, ExcelDnaUtil.WindowHandle))
                    return;
                resolution = retryResolution;
            }

            if (resolution == null || resolution.PngBytes == null || resolution.PngBytes.Length == 0)
            {
                DialogHelper.ShowInfo(
                    "No valid SMILES, InChI, CDXML, or chemical name/CAS found in the active cell or on clipboard.\nPlease select a structure cell or copy a SMILES string (e.g. CC(=O)Oc1ccccc1C(=O)O), CAS number (e.g. 50-78-2), or compound name (e.g. Aspirin) and try again.",
                    ExcelDnaUtil.WindowHandle);
                return;
            }

            string? ket = resolution.Ket;
            string? smiles = resolution.Smiles;

            if (!MoleculeRenderer.TryValidateExcelFormulaStructure(smiles, ket, requireInchi: false, out var validatedSmiles, out var blockWarning) ||
                string.IsNullOrEmpty(validatedSmiles))
            {
                DialogHelper.ShowWarning(
                    blockWarning ?? "Only structures convertible to SMILES can be pasted into Excel cells.",
                    ExcelDnaUtil.WindowHandle);
                return;
            }

            if (app.ActiveCell is MSExcel.Range targetCell)
            {
                if (!TryBuildFormulaStringExpression(validatedSmiles!, out var expr, showWarning: true))
                    return;

                try
                {
                    if (Convert.ToDouble(targetCell.RowHeight) < 85) targetCell.RowHeight = 95;
                    if (Convert.ToDouble(targetCell.ColumnWidth) < 16) targetCell.ColumnWidth = 20;
                }
                catch { }

                var funcName = CellImages.NativeImagesUnsupported ? "SMILES2IMG.FLOAT" : "SMILES2IMG";
                targetCell.Formula = $"={funcName}({expr})";
                return;
            }
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred during quick paste: " + ex.Message, ExcelDnaUtil.WindowHandle);
        }
    }

    private static bool TryBatchConvertSelectedColumn(MSExcel.Application app, MSExcel.Worksheet sheet)
    {
        try
        {
            if (app.Selection is not MSExcel.Range selRange) return false;
            if (selRange.Areas.Count != 1) return false;

            int rows = selRange.Rows.Count;
            int cols = selRange.Columns.Count;
            if (cols != 1 || rows < 2 || rows > 2000) return false;

            if (selRange.Value2 is not object[,] vals || selRange.Formula is not object[,] forms)
                return false;

            int srcCol = selRange.Column;
            int startRow = selRange.Row;
            var adjRange = (MSExcel.Range)sheet.Range[sheet.Cells[startRow, srcCol + 1], sheet.Cells[startRow + rows - 1, srcCol + 1]];
            var adjVals = adjRange.Value2 as object[,];
            var adjForms = adjRange.Formula as object[,];

            bool useFloat = CellImages.NativeImagesUnsupported;
            var outGrid = new object[rows, 1];
            int converted = 0;
            int blockedNonEmpty = 0;

            for (int r = 1; r <= rows; r++)
            {
                string adjValStr = Convert.ToString(adjVals != null ? adjVals[r, 1] : null) ?? "";
                string adjFormStr = Convert.ToString(adjForms != null ? adjForms[r, 1] : null) ?? "";
                outGrid[r - 1, 0] = adjFormStr;

                string srcForm = Convert.ToString(forms[r, 1]) ?? "";
                string srcVal = (Convert.ToString(vals[r, 1]) ?? "").Trim();
                if (srcForm.StartsWith("=", StringComparison.Ordinal) || string.IsNullOrEmpty(srcVal))
                    continue;

                string? funcName = null;
                if (MoleculeRenderer.IsInchi(srcVal))
                    funcName = useFloat ? "INCHI2IMG.FLOAT" : "INCHI2IMG";
                else if (MoleculeRenderer.IsLikelySmiles(srcVal) && !MoleculeActionHelper.IsAmbiguousPlainAlphaSmiles(srcVal))
                    funcName = useFloat ? "SMILES2IMG.FLOAT" : "SMILES2IMG";
                else if (PubChemResolver.IsValidCasNumber(srcVal) || !string.IsNullOrEmpty(PubChemResolver.ResolveNameToSmilesOffline(srcVal)))
                    funcName = useFloat ? "NAME2IMG.FLOAT" : "NAME2IMG";

                if (funcName == null)
                    continue;

                if (!string.IsNullOrEmpty(adjValStr) || !string.IsNullOrEmpty(adjFormStr))
                {
                    blockedNonEmpty++;
                    continue;
                }

                string cellRef = ((MSExcel.Range)selRange.Cells[r, 1]).get_Address(false, false);
                outGrid[r - 1, 0] = $"={funcName}({cellRef})";
                converted++;
            }

            if (converted == 0)
            {
                if (blockedNonEmpty > 0)
                {
                    MoleculeNotification.NotifyWarning("Quick Insert",
                        $"Skipped batch insert: adjacent column already contains data ({blockedNonEmpty} row(s)). Clear the right column first.");
                    return true;
                }
                return false;
            }

            var prevScreen = app.ScreenUpdating;
            try
            {
                app.ScreenUpdating = false;
                adjRange.Formula = outGrid;
                try
                {
                    if (Convert.ToDouble(adjRange.ColumnWidth) < 16) adjRange.ColumnWidth = 20;
                }
                catch { }
            }
            finally
            {
                try { app.ScreenUpdating = prevScreen; } catch { }
            }

            MoleculeNotification.NotifyInfo("Quick Insert",
                blockedNonEmpty > 0
                    ? $"Created {converted} formula(s) in adjacent column (skipped {blockedNonEmpty} occupied cell(s))"
                    : $"Created {converted} structure formula(s) in adjacent column");
            return true;
        }
        catch
        {
            return false;
        }
    }

    internal const int ExcelErrorNaComCode = unchecked((int)0x800A07FA); // xlErrNA (2042) = -2146826246 (#N/A)

    /// <summary>
    /// Marks all #N/A PubChem-dependent name lookup formula cells (NAME2IMG, NAME2IMG.FLOAT,
    /// NAME2SMILES, SMILES2NAME, INCHI2NAME) in the active workbook as dirty and triggers
    /// recalculation when Online Lookup transitions from OFF to ON for that workbook.
    /// </summary>
    public static int RecalculateBlockedNameFormulas(MSExcel.Application app)
    {
        const int MaxCellsToScan = 5000;
        int recalculated = 0;

        try
        {
            var wb = app?.ActiveWorkbook;
            if (wb == null)
                return 0;

            var sheets = new System.Collections.Generic.List<MSExcel.Worksheet>();
            MSExcel.Worksheet? activeSheet = null;
            try { activeSheet = app!.ActiveSheet as MSExcel.Worksheet; } catch { }
            if (activeSheet != null)
                sheets.Add(activeSheet);

            try
            {
                foreach (object item in wb.Worksheets)
                {
                    if (item is MSExcel.Worksheet ws &&
                        !string.Equals(ws.Name, CellImages.SheetName, StringComparison.OrdinalIgnoreCase) &&
                        (activeSheet == null || !string.Equals(ws.Name, activeSheet.Name, StringComparison.OrdinalIgnoreCase)))
                    {
                        sheets.Add(ws);
                    }
                }
            }
            catch { }

            int scanned = 0;
            foreach (var sheet in sheets)
            {
                if (scanned >= MaxCellsToScan) break;

                MSExcel.Range? errRange = null;
                try
                {
                    errRange = sheet.UsedRange.SpecialCells(
                        MSExcel.XlCellType.xlCellTypeFormulas,
                        MSExcel.XlSpecialCellsValue.xlErrors);
                }
                catch
                {
                    // COMException 0x800A03EC ("No cells were found") when no error formula cells exist.
                    continue;
                }

                if (errRange == null) continue;

                int sheetDirty = 0;
                foreach (MSExcel.Range area in errRange.Areas)
                {
                    foreach (MSExcel.Range cell in area.Cells)
                    {
                        if (++scanned > MaxCellsToScan) break;
                        try
                        {
                            var val = cell.Value2;
                            if (val is int errCode && errCode == ExcelErrorNaComCode)
                            {
                                var formula = Convert.ToString((object?)cell.Formula);
                                if (ExcelFormulaRewriter.IsNameLookupFormula(formula))
                                {
                                    cell.Dirty();
                                    recalculated++;
                                    sheetDirty++;
                                }
                            }
                        }
                        catch { }
                    }
                    if (scanned > MaxCellsToScan) break;
                }

                if (sheetDirty > 0)
                {
                    try { sheet.Calculate(); } catch { }
                }
            }
        }
        catch (Exception ex)
        {
            LogDisplay.WriteLine("Auto-recalculate #N/A name formulas failed: " + ex.Message);
        }

        return recalculated;
    }

    [ExcelCommand(Name = "ToggleOnlineLookupOnCommand", MenuName = "SMILES2IMG", MenuText = "Enable Online Lookup")]
    public static void ToggleOnlineLookupOnCommand()
    {
        NetworkPolicyManager.SetOnlineLookupEnabled(true);
    }

    [ExcelCommand(Name = "ToggleOnlineLookupOffCommand", MenuName = "SMILES2IMG", MenuText = "Disable Online Lookup (Offline Mode)")]
    public static void ToggleOnlineLookupOffCommand()
    {
        NetworkPolicyManager.SetOnlineLookupEnabled(false);
    }

    [ExcelCommand(MenuName = "SMILES2IMG", MenuText = "Insert 3D Structure (Mol*)")]
    public static void InsertMolstarCommand()
    {
        try
        {
            var app = (MSExcel.Application)ExcelDnaUtil.Application;
            ExcelMolstarManager.InsertMolstarStructure(app);
        }
        catch (Exception ex)
        {
            LogDisplay.WriteLine("Mol* insert error: " + ex.Message);
        }
    }

    [ExcelCommand(MenuName = "SMILES2IMG", MenuText = "Edit 3D Structure (Mol*)")]
    public static void EditMolstarCommand()
    {
        try
        {
            var app = (MSExcel.Application)ExcelDnaUtil.Application;
            ExcelMolstarManager.EditSelectedMolstar(app);
        }
        catch (Exception ex)
        {
            LogDisplay.WriteLine("Mol* edit error: " + ex.Message);
        }
    }

    [ExcelCommand(MenuName = "SMILES2IMG", MenuText = "Copy as Vector SVG")]
    public static void CopySelectedMoleculeSvgCommand()
    {
        try
        {
            var app = (MSExcel.Application)ExcelDnaUtil.Application;
            var targetShape = GetSelectedShape(app);
            string? targetData = targetShape != null
                ? (ExtractStructure(targetShape) ?? ExtractSmiles(targetShape))
                : (app.ActiveCell is MSExcel.Range cell ? (ExtractKetFromCell(cell) ?? ExtractSmilesFromCell(cell)) : null);

            MoleculeActionHelper.CopySvg(
                targetData,
                "Could not render SVG from the selected cell or object.",
                title: "Vector SVG",
                successMessage: "Scalable SVG copied to clipboard");
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning("Copy SVG", "Error copying SVG: " + ex.Message);
        }
    }

    [ExcelCommand(MenuName = "SMILES2IMG", MenuText = "Batch Style: Standard Color (Transparent)")]
    public static void BatchStyleColorTransCommand()
        => ApplyBatchStyle(BatchStylePresets.ColorTrans);

    [ExcelCommand(MenuName = "SMILES2IMG", MenuText = "Batch Style: Publication B&W (ACS Style)")]
    public static void BatchStyleBwCommand()
        => ApplyBatchStyle(BatchStylePresets.Bw);

    [ExcelCommand(MenuName = "SMILES2IMG", MenuText = "Batch Style: White Background (Color)")]
    public static void BatchStyleWhiteBgCommand()
        => ApplyBatchStyle(BatchStylePresets.WhiteBg);

    [ExcelCommand(MenuName = "SMILES2IMG", MenuText = "Batch Style: Dark Mode (White Ink)")]
    public static void BatchStyleDarkCommand()
        => ApplyBatchStyle(BatchStylePresets.Dark);

    public static int ApplyBatchStyle(BatchStylePreset preset)
        => ApplyBatchStyle(preset.Background, preset.Style, preset.Label);

    public static int ApplyBatchStyle(string background, string style, string presetLabel = "Preset")
    {
        int updated = 0;
        int formulasUpdated = 0;
        int skippedComposite = 0;
        try
        {
            var app = (MSExcel.Application)ExcelDnaUtil.Application;
            if (app.ActiveSheet is not MSExcel.Worksheet sheet) return 0;

            var options = RenderOptions.Parse(background, style, null);
            var selectedShape = GetSelectedShape(app);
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

                if (selectedShape == null)
                {
                    var used = sheet.UsedRange;
                    MSExcel.Range? scanRange = used;
                    try
                    {
                        object? rawSelection = app.Selection;
                        if (rawSelection is MSExcel.Range selRange &&
                            used != null &&
                            Convert.ToDouble((object?)selRange.CountLarge) > 1)
                        {
                            hasMultiCellSelection = true;
                            scanRange = app.Intersect(selRange, used);
                        }
                    }
                    catch { }

                    if (scanRange != null)
                    {
                        void RewriteSingleCell(MSExcel.Range cell)
                        {
                            string formula = Convert.ToString((object?)cell.Formula) ?? "";
                            if (string.IsNullOrEmpty(formula) || !formula.StartsWith("=", StringComparison.Ordinal))
                                return;

                            var status = ExcelFormulaRewriter.TryRewriteImageStyle(formula, background, style, out var rewritten);
                            if (status == FormulaRewriteStatus.Updated)
                            {
                                cell.Formula = rewritten;
                                updated++;
                                formulasUpdated++;
                            }
                            else if (status == FormulaRewriteStatus.SkippedComposite)
                            {
                                skippedComposite++;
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
                                                        var status = ExcelFormulaRewriter.TryRewriteImageStyle(f, background, style, out var rewritten);
                                                        if (status == FormulaRewriteStatus.Updated)
                                                        {
                                                            grid[r, c] = rewritten;
                                                            updated++;
                                                            formulasUpdated++;
                                                            areaChanged = true;
                                                        }
                                                        else if (status == FormulaRewriteStatus.SkippedComposite)
                                                        {
                                                            skippedComposite++;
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
                    }
                }

                if (selectedShape != null || !hasMultiCellSelection)
                {
                    try
                    {
                        // Single-pass collection caching raw structure & rendered PNGs across duplicate molecules.
                        var shapesToUpdate = new System.Collections.Generic.List<(MSExcel.Shape Shape, string RawStructure)>();
                        var candidates = new System.Collections.Generic.List<MSExcel.Shape>();
                        if (selectedShape != null)
                            candidates.Add(selectedShape);
                        else
                            foreach (MSExcel.Shape shapeItem in sheet.Shapes) candidates.Add(shapeItem);

                        foreach (var s in candidates)
                        {
                            string? title = null;
                            try { title = s.Title; } catch { }
                            if (!string.IsNullOrEmpty(title) && FloatingPictures.TryParseTitle(title, out _, out _))
                                continue;

                            if (StructureMetadata.IsMolstar(s.AlternativeText, title))
                                continue;

                            var raw = ExtractStructure(s);
                            if (!string.IsNullOrEmpty(raw))
                                shapesToUpdate.Add((s, raw!));
                        }

                        var renderCache = new System.Collections.Generic.Dictionary<string, (byte[] Png, string? Ket, string? Smiles)>(StringComparer.Ordinal);
                        foreach (var (s, raw) in shapesToUpdate)
                        {
                            if (!renderCache.TryGetValue(raw, out var rendered))
                            {
                                if (!MoleculeRenderer.TryRenderStructure(raw, options, out var pngBytes, out var ket, out var smiles) || pngBytes == null)
                                    continue;
                                rendered = (pngBytes, ket, smiles);
                                renderCache[raw] = rendered;
                            }
                            ReplaceShape(s, rendered.Ket, rendered.Smiles, rendered.Png, selectNew: false);
                            updated++;
                        }
                    }
                    catch { }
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
                MoleculeNotification.NotifyInfo(BatchStylePresets.NotificationTitle, $"Updated {updated} structure(s) to {presetLabel} (skipped {skippedComposite} composite formula(s))");
            else if (updated > 0)
                MoleculeNotification.NotifyInfo(BatchStylePresets.NotificationTitle, $"Updated {updated} structure(s) to {presetLabel}");
            else if (skippedComposite > 0)
                MoleculeNotification.NotifyWarning(BatchStylePresets.NotificationTitle, $"Skipped {skippedComposite} composite formula(s); apply style to standalone image formulas or shapes.");
            else
                MoleculeNotification.NotifyWarning(BatchStylePresets.NotificationTitle, "No SMILES structures found on the active sheet.");
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning(BatchStylePresets.NotificationTitle, "Error applying batch style: " + ex.Message);
        }
        return updated;
    }
}
