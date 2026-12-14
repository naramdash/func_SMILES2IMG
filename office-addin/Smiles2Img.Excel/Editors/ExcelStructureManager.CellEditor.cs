using System;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Logging;
using Smiles2Img.Editors;
using Smiles2Img.Excel.Formulas;
using Smiles2Img.Excel.Images;
using Smiles2Img.Office;
using Smiles2Img.Rendering;
using Smiles2Img.UI;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel.Editors;

/// <summary>
/// In-cell Ketcher editing workflow and worksheet double-click handling for Excel formula cells.
/// </summary>
public static partial class ExcelStructureManager
{
    private static void OnSheetBeforeDoubleClick(object sh, MSExcel.Range target, ref bool cancel)
    {
        if (!AddIn.IsOpen || isEditing) return;
        try
        {
            var cell = (MSExcel.Range)target.Cells[1, 1];
            string formula = Convert.ToString((object?)cell.Formula) ?? "";

            if (!string.IsNullOrEmpty(formula) && ExcelFormulaRewriter.ContainsImageFormula(formula))
            {
                cancel = true;
                var address = cell.Address;
                var sheet = (MSExcel.Worksheet)sh;
                isEditing = true;
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try
                    {
                        if (!AddIn.IsOpen) return;
                        OpenEditor(sheet, address);
                    }
                    finally { isEditing = false; }
                });
            }
        }
        catch (Exception ex)
        {
            isEditing = false;
            LogDisplay.WriteLine("ExcelStructureManager double-click error: " + ex.Message);
        }
    }

    internal static string ResolveKetcherPreloadFromCellText(string? raw)
    {
        if (string.IsNullOrWhiteSpace(raw))
            return "";

        var trimmed = raw!.Trim();
        if (trimmed.StartsWith("SMILES:", StringComparison.OrdinalIgnoreCase))
            trimmed = trimmed.Substring(7).Trim();
        if (string.IsNullOrEmpty(trimmed))
            return "";

        if (MoleculeRenderer.IsLikelySmiles(trimmed))
            return trimmed;

        if (MoleculeRenderer.IsInchi(trimmed))
            return MoleculeRenderer.TryConvertToSmiles(trimmed) ?? trimmed;

        if (MoleculeRenderer.IsKet(trimmed) || MoleculeRenderer.IsCdxml(trimmed))
            return MoleculeRenderer.TryConvertToSmiles(trimmed) ?? "";

        return "";
    }

    private static bool IsSameWorksheetCell(MSExcel.Range a, MSExcel.Range b)
    {
        try
        {
            if (a.Row != b.Row || a.Column != b.Column)
                return false;
            var wsA = a.Parent as MSExcel.Worksheet;
            var wsB = b.Parent as MSExcel.Worksheet;
            if (wsA == null || wsB == null || !string.Equals(wsA.Name, wsB.Name, StringComparison.OrdinalIgnoreCase))
                return false;
            var wbA = wsA.Parent as MSExcel.Workbook;
            var wbB = wsB.Parent as MSExcel.Workbook;
            return string.Equals(wbA?.Name ?? "", wbB?.Name ?? "", StringComparison.OrdinalIgnoreCase);
        }
        catch
        {
            return false;
        }
    }

    private static string ReadCellDisplayValue(MSExcel.Range targetCell)
    {
        try
        {
            var rawVal = targetCell.Value2;
            if (rawVal == null || rawVal is int) // int is Excel COM CVErr (#VALUE!, #N/A, etc.)
                return "";
            return Convert.ToString(rawVal) ?? "";
        }
        catch
        {
            return "";
        }
    }

    internal static void OpenEditor(MSExcel.Worksheet sheet, string address)
    {
        try
        {
            var cell = (MSExcel.Range)sheet.Range[address];
            string formula = Convert.ToString((object?)cell.Formula) ?? "";
            string val = ReadCellDisplayValue(cell);

            MSExcel.Range? resolvedRefCell = null;
            var plan = ExcelFormulaRewriter.PlanInCellEdit(
                formula,
                val,
                refAddr =>
                {
                    try
                    {
                        var app = (MSExcel.Application)sheet.Application;
                        var refCell = ResolveSingleRefCell(app, sheet, refAddr);
                        resolvedRefCell = refCell;
                        string refFormula = Convert.ToString((object?)refCell.Formula) ?? "";
                        string refVal = ReadCellDisplayValue(refCell);
                        string displayAddr = refCell.get_Address(false, false);
                        if (refCell.Parent is MSExcel.Worksheet refWs &&
                            !string.Equals(refWs.Name, sheet.Name, StringComparison.OrdinalIgnoreCase))
                        {
                            displayAddr = $"{refWs.Name}!{displayAddr}";
                        }
                        return new ReferencedCellSnapshot(
                            found: true,
                            isSameCell: IsSameWorksheetCell(cell, refCell),
                            displayAddress: displayAddr,
                            formula: refFormula,
                            value: refVal);
                    }
                    catch
                    {
                        resolvedRefCell = null;
                        return new ReferencedCellSnapshot(false, false, refAddr, "", "");
                    }
                });

            if (plan.Mode == InCellEditMode.Blocked)
            {
                DialogHelper.ShowWarning(
                    plan.BlockMessage ?? "This cell cannot be edited directly in Ketcher.",
                    ExcelDnaUtil.WindowHandle);
                return;
            }

            var targetCellToWrite = plan.Mode == InCellEditMode.EditReferencedSourceCell && resolvedRefCell != null
                ? resolvedRefCell
                : cell;
            var editorLabel = plan.Mode == InCellEditMode.EditReferencedSourceCell && !string.IsNullOrWhiteSpace(plan.ReferencedDisplayAddress)
                ? plan.ReferencedDisplayAddress!
                : targetCellToWrite.Address;
            var initialSmiles = ResolveKetcherPreloadFromCellText(plan.InitialInput);
            string? existingFormulaStyle = null;
            if (ExcelFormulaRewriter.TryExtractTopLevelArgs(formula, out _, out _, out var styleArg, out _) &&
                ExcelFormulaRewriter.TryUnquoteExcelString(styleArg, out var unquotedStyle) &&
                !string.IsNullOrWhiteSpace(unquotedStyle))
            {
                existingFormulaStyle = unquotedStyle.Trim();
            }

            bool hasExistingFormula = formula.TrimStart().StartsWith("=", StringComparison.Ordinal);
            bool fallbackToFloatingShape = false;

            using var form = KetcherForm.Rent(editorLabel, initialSmiles, existingFormulaStyle);
            form.BeforeAcceptConfirm = (smilesCandidate, ketCandidate, ownerHandle) =>
            {
                fallbackToFloatingShape = false;
                bool hasContent = !string.IsNullOrWhiteSpace(smilesCandidate) || MoleculeRenderer.HasRenderableKetContent(ketCandidate);
                if (!hasContent)
                {
                    DialogHelper.ShowWarning("The Ketcher canvas is empty. Please draw a structure first.", ownerHandle);
                    return false;
                }

                if (MoleculeRenderer.TryValidateExcelFormulaStructure(smilesCandidate, ketCandidate, out _, out var warning))
                    return true;

                var prompt = BuildFloatingFallbackPrompt(warning, hasExistingFormula);
                if (DialogHelper.ConfirmYesNo(prompt, ownerHandle, MessageBoxIcon.Warning) == DialogResult.Yes)
                {
                    fallbackToFloatingShape = true;
                    return true;
                }

                return false;
            };
            var result = DialogHelper.ShowModalDialog(form, ExcelDnaUtil.WindowHandle);

            if (result == DialogResult.OK && (!string.IsNullOrWhiteSpace(form.ResultSmiles) || !string.IsNullOrWhiteSpace(form.ResultKet)))
            {
                var newSmiles = form.ResultSmiles?.Trim();
                var newKet = form.ResultKet?.Trim();
                if (!string.IsNullOrEmpty(newKet))
                {
                    newKet = StructureMetadata.CompactKet(newKet);
                }

                if (fallbackToFloatingShape)
                {
                    var pngBytes = KetcherResultHelper.ResolvePngBytes(form, newKet, newSmiles);
                    if (pngBytes == null || pngBytes.Length == 0)
                    {
                        DialogHelper.ShowWarning("Could not render the drawn diagram as a 2D picture.", ExcelDnaUtil.WindowHandle);
                        return;
                    }

                    string? initialStyle = string.Equals(form.ResultBackground, "white", StringComparison.OrdinalIgnoreCase)
                        ? "bg=white"
                        : null;

                    InsertFloating2DShape(sheet, cell, newKet, newSmiles, pngBytes, selectNew: true, style: initialStyle);
                    MoleculeNotification.NotifyInfo("Freeform 2D Picture (KET)", "Inserted standalone 2D picture on worksheet");
                    return;
                }

                if (!MoleculeRenderer.TryValidateExcelFormulaStructure(newSmiles, newKet, out var dataToWrite, out var validationWarning) ||
                    string.IsNullOrEmpty(dataToWrite))
                {
                    DialogHelper.ShowWarning(
                        validationWarning ?? "Only structures convertible to SMILES can be inserted into Excel cells.",
                        ExcelDnaUtil.WindowHandle);
                    return;
                }

                MSExcel.Workbook? activeWb = null;
                try { activeWb = (cell.Parent as MSExcel.Worksheet)?.Parent as MSExcel.Workbook; } catch { }
                if (!ExcelFormulaRewriter.TryBuildInCellEditWrite(
                        plan,
                        formula,
                        dataToWrite!,
                        CellImages.IsUnsupportedForWorkbook(activeWb),
                        s => TryBuildFormulaStringExpression(s, out var e) ? (true, e) : (false, ""),
                        out var writeResult))
                {
                    return;
                }

                if (writeResult.AutoResizeCell)
                {
                    try
                    {
                        if (Convert.ToDouble(cell.RowHeight) < 85) cell.RowHeight = 95;
                        if (Convert.ToDouble(cell.ColumnWidth) < 16) cell.ColumnWidth = 20;
                    }
                    catch { }
                }

                var writeTarget = writeResult.WriteToReferencedCell ? resolvedRefCell : cell;
                if (writeTarget == null) return;

                if (writeResult.WriteFormula)
                    writeTarget.Formula = writeResult.Content;
                else
                    writeTarget.Value2 = writeResult.Content;

                if (!string.IsNullOrEmpty(writeResult.UpdatedCallerFormula))
                    cell.Formula = writeResult.UpdatedCallerFormula;
            }
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while launching editor: " + ex.Message, ExcelDnaUtil.WindowHandle);
        }
    }
}
