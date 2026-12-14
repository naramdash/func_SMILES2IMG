using System;
using System.Collections.Generic;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Logging;
using Smiles2Img.Excel.Formulas;
using Smiles2Img.Excel.Images;
using Smiles2Img.Network;
using Smiles2Img.Office;
using Smiles2Img.Rendering;
using Smiles2Img.UI;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel.Editors;

public static partial class ExcelStructureManager
{
    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Paste Structure")]
    public static void PasteStructureCommand()
    {
        try
        {
            var app = (MSExcel.Application)ExcelDnaUtil.Application;
            if (app.ActiveSheet is not MSExcel.Worksheet sheet) return;

            // 1. Multi-cell 1-column batch formula conversion (e.g. selecting A2:A20 plain-text SMILES/InChI/Names -> writes formulas into empty B2:B20)
            if (TryBatchConvertSelectedColumn(app, sheet))
                return;

            // 2. Selection-first parity (matches Word & PowerPoint): check single active cell plain text before clipboard
            string? activeCellText = null;
            if (app.ActiveCell is MSExcel.Range activeCell)
            {
                string cellFormula = Convert.ToString((object?)activeCell.Formula) ?? "";
                string cellVal = Convert.ToString((object?)activeCell.Value2)?.Trim() ?? "";
                if (!cellFormula.StartsWith("=", StringComparison.Ordinal) && !string.IsNullOrEmpty(cellVal))
                    activeCellText = cellVal;
            }

            var candidates = new List<PasteStructureCandidate>(5)
            {
                new(activeCellText)
            };
            SafeClipboard.AppendPasteStructureClipboardCandidates(candidates);

            var outcome = PasteStructureWorkflow.ResolveCandidates(
                candidates, RenderOptions.Default, ExcelDnaUtil.WindowHandle, out var resolution);

            if (outcome == PasteStructureOutcome.HandledOrCancelled)
                return;

            if (outcome != PasteStructureOutcome.Resolved || resolution == null || resolution.PngBytes == null || resolution.PngBytes.Length == 0)
            {
                DialogHelper.ShowInfo(
                    "No valid SMILES, InChI, ChemDraw (CDX/CDXML), or chemical name/CAS found in the active cell or on clipboard.\nPlease select a structure cell or copy a ChemDraw structure (Ctrl+C), SMILES string (e.g. CC(=O)Oc1ccccc1C(=O)O), CAS number (e.g. 50-78-2), or compound name (e.g. Aspirin) and try again.",
                    ExcelDnaUtil.WindowHandle);
                return;
            }

            string? ket = resolution.Ket;
            string? smiles = resolution.Smiles;

            if (!MoleculeRenderer.TryValidateExcelFormulaStructure(smiles, ket, out var validatedSmiles, out var blockWarning) ||
                string.IsNullOrEmpty(validatedSmiles))
            {
                var anchorCell = app.ActiveCell as MSExcel.Range;
                bool hasExistingFormula = false;
                if (anchorCell != null)
                {
                    try { hasExistingFormula = (Convert.ToString((object?)anchorCell.Formula) ?? "").StartsWith("=", StringComparison.Ordinal); }
                    catch { }
                }

                var fallbackPrompt = BuildFloatingFallbackPrompt(blockWarning, hasExistingFormula, fromPaste: true);
                if (DialogHelper.ConfirmYesNo(fallbackPrompt, ExcelDnaUtil.WindowHandle, MessageBoxIcon.Warning) == DialogResult.Yes)
                {
                    InsertFloating2DShape(sheet, anchorCell, ket, smiles, resolution.PngBytes, selectNew: true);
                    MoleculeNotification.NotifyInfo("Freeform 2D Picture (KET)", "Inserted standalone 2D picture on worksheet");
                }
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

                var activeWb = (targetCell.Parent as MSExcel.Worksheet)?.Parent as MSExcel.Workbook;
                var funcName = CellImages.IsUnsupportedForWorkbook(activeWb) ? "SMILES2IMG.FLOAT" : "SMILES2IMG";
                targetCell.Formula = $"={funcName}({expr})";
                return;
            }
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while pasting structure: " + ex.Message, ExcelDnaUtil.WindowHandle);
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

            bool useFloat = CellImages.IsUnsupportedForWorkbook(sheet.Parent as MSExcel.Workbook);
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

                string? formulaToWrite = null;
                string cellRef = ((MSExcel.Range)selRange.Cells[r, 1]).get_Address(false, false);
                if (MoleculeRenderer.IsInchi(srcVal))
                {
                    var imgFunc = useFloat ? "SMILES2IMG.FLOAT" : "SMILES2IMG";
                    formulaToWrite = $"={imgFunc}(INCHI2SMILES({cellRef}))";
                }
                else if (MoleculeRenderer.IsLikelySmiles(srcVal) && !PasteStructureWorkflow.IsAmbiguousPlainAlphaSmiles(srcVal))
                {
                    var imgFunc = useFloat ? "SMILES2IMG.FLOAT" : "SMILES2IMG";
                    formulaToWrite = $"={imgFunc}({cellRef})";
                }
                else if (PubChemResolver.IsValidCasNumber(srcVal))
                {
                    var imgFunc = useFloat ? "SMILES2IMG.FLOAT" : "SMILES2IMG";
                    formulaToWrite = $"={imgFunc}(CAS2SMILES({cellRef}))";
                }
                else if (!string.IsNullOrEmpty(PubChemResolver.ResolveNameToSmilesOffline(srcVal)))
                {
                    var imgFunc = useFloat ? "SMILES2IMG.FLOAT" : "SMILES2IMG";
                    formulaToWrite = $"={imgFunc}(NAME2SMILES({cellRef}))";
                }

                if (formulaToWrite == null)
                    continue;

                if (!string.IsNullOrEmpty(adjValStr) || !string.IsNullOrEmpty(adjFormStr))
                {
                    blockedNonEmpty++;
                    continue;
                }

                outGrid[r - 1, 0] = formulaToWrite;
                converted++;
            }

            if (converted == 0)
            {
                if (blockedNonEmpty > 0)
                {
                    MoleculeNotification.NotifyWarning("Paste Structure",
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

            MoleculeNotification.NotifyInfo("Paste Structure",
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
    /// Marks all #N/A PubChem-dependent name/CAS lookup formula cells (NAME2SMILES, SMILES2NAME,
    /// CAS2SMILES, SMILES2CAS, CAS2NAME, NAME2CAS, including composed =SMILES2IMG(NAME2SMILES(...)) /
    /// =SMILES2IMG(CAS2SMILES(...))) in the active workbook as dirty and triggers recalculation when
    /// Online Lookup transitions from OFF to ON for that workbook.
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

            var sheets = new List<MSExcel.Worksheet>();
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
                    try
                    {
                        var rawVals = area.Value2;
                        var rawFormulas = area.Formula;
                        if (rawVals is object[,] vGrid && rawFormulas is object[,] fGrid)
                        {
                            int rows = vGrid.GetLength(0);
                            int cols = vGrid.GetLength(1);
                            for (int r = 1; r <= rows && scanned < MaxCellsToScan; r++)
                            {
                                for (int c = 1; c <= cols && scanned < MaxCellsToScan; c++)
                                {
                                    scanned++;
                                    if (vGrid[r, c] is int errCode && errCode == ExcelErrorNaComCode)
                                    {
                                        var formula = Convert.ToString(fGrid[r, c]);
                                        if (ExcelFormulaRewriter.IsNameLookupFormula(formula))
                                        {
                                            try
                                            {
                                                ((MSExcel.Range)area.Cells[r, c]).Dirty();
                                                recalculated++;
                                                sheetDirty++;
                                            }
                                            catch { }
                                        }
                                    }
                                }
                            }
                        }
                        else if (scanned < MaxCellsToScan)
                        {
                            scanned++;
                            if (rawVals is int errCode && errCode == ExcelErrorNaComCode)
                            {
                                var formula = Convert.ToString(rawFormulas);
                                if (ExcelFormulaRewriter.IsNameLookupFormula(formula))
                                {
                                    area.Dirty();
                                    recalculated++;
                                    sheetDirty++;
                                }
                            }
                        }
                    }
                    catch { }
                    if (scanned >= MaxCellsToScan) break;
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
}
