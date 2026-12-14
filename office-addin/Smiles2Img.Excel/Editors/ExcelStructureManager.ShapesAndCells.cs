using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Logging;
using Microsoft.Office.Core;
using Smiles2Img.Rendering;
using Smiles2Img.Network;
using Smiles2Img.Editors;
using Smiles2Img.UI;
using Smiles2Img.Office;
using Smiles2Img.Excel.Formulas;
using Smiles2Img.Excel.Images;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel.Editors;

/// <summary>
/// Handles Excel worksheet formula cell resolution, KET canvas shape creation/replacement,
/// and structure/SMILES extraction.
/// </summary>
public static partial class ExcelStructureManager
{
    private static readonly Regex FormulaRefPattern = new(
        @"(?<func>SMILES[A-Z0-9_.]*|INCHI2(?:SMILES|INCHIKEY)|NAME2(?:SMILES|CAS)|CAS2(?:SMILES|NAME))\s*\(\s*(?:(?<literal>""(?:""""|[^""])*""(?:\s*&\s*""(?:""""|[^""])*"")*)|(?<ref>(?:'[^']+'!)?[^,)\s]+))",
        RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly Regex FormulaStringChunkPattern = new(
        @"""((?:""""|[^""])*)""",
        RegexOptions.Compiled);

    internal static bool IsMultiCellRange(MSExcel.Range range)
    {
        try
        {
            return Convert.ToDouble(range.CountLarge) > 1.0;
        }
        catch
        {
            return false;
        }
    }

    public static void EditSelectedMolecule(MSExcel.Application app)
    {
        var shape = GetSelectedShape(app);
        if (shape != null)
        {
            if (StructureMetadata.IsMolstar(shape.AlternativeText, shape.Title))
            {
                ExcelMolstarManager.EditSelectedMolstar(app, shape);
                return;
            }

            var structStr = ExtractStructure(shape);
            if (!string.IsNullOrEmpty(structStr))
            {
                EditShape(app, shape);
                return;
            }

            DialogHelper.ShowInfo("The selected object is not a SMILES or KET molecular structure image.", ExcelDnaUtil.WindowHandle);
            return;
        }

        if (app.ActiveCell is MSExcel.Range cell)
        {
            var sheet = (MSExcel.Worksheet)app.ActiveSheet;
            OpenEditor(sheet, cell.Address);
        }
    }

    public static void EditShape(MSExcel.Application app, MSExcel.Shape targetShape)
    {
        try
        {
            if (StructureMetadata.IsMolstar(targetShape.AlternativeText, targetShape.Title))
            {
                ExcelMolstarManager.EditSelectedMolstar(app, targetShape);
                return;
            }

            string? shapeTitle = null, shapeAlt = null;
            try { shapeTitle = targetShape.Title; } catch { }
            try { shapeAlt = targetShape.AlternativeText; } catch { }

            // Formula-bound SMILES2IMG.FLOAT pictures belong to their underlying formula cell;
            // route double-click / Edit Structure through OpenEditor so the cell formula (or its
            // referenced source cell) is edited and conversion-bridge guardrails apply consistently.
            if (!string.IsNullOrEmpty(shapeTitle) && FloatingPictures.TryParseTitle(shapeTitle, out _, out _))
            {
                try
                {
                    if (targetShape.Parent is MSExcel.Worksheet ownerSheet)
                    {
                        var anchorCell = FloatingPictures.Anchor(targetShape);
                        if (anchorCell != null && FloatingPictures.HasFormula(anchorCell))
                        {
                            OpenEditor(ownerSheet, anchorCell.Address);
                            return;
                        }
                    }
                }
                catch { }
            }

            var currentStructure = ExtractStructure(targetShape);
            if (string.IsNullOrEmpty(currentStructure)) return;

            var existingStyle = StructureMetadata.ExtractStyle(shapeTitle, shapeAlt);
            var existingHighlight = StructureMetadata.ExtractHighlight(shapeTitle, shapeAlt);

            using var form = KetcherForm.Rent("Canvas", currentStructure ?? "", existingStyle);
            var result = DialogHelper.ShowModalDialog(form, ExcelDnaUtil.WindowHandle);

            if (result == DialogResult.OK && (!string.IsNullOrWhiteSpace(form.ResultKet) || !string.IsNullOrWhiteSpace(form.ResultSmiles)))
            {
                var newKet = form.ResultKet;
                var newSmiles = form.ResultSmiles?.Trim() ?? "";
                var newPngBytes = KetcherResultHelper.ResolvePngBytesWithPreservedStyle(
                    form, newKet, newSmiles, existingStyle, existingHighlight, out var effectiveStyle);
                if (newPngBytes == null) return;

                ReplaceShape(targetShape, newKet, newSmiles, newPngBytes, selectNew: true, style: effectiveStyle, highlight: existingHighlight);
            }
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while editing structure:\n" + ex.Message, ExcelDnaUtil.WindowHandle);
        }
    }

    internal static (float Width, float Height) ComputeFloating2DSize(byte[] pngBytes)
    {
        var (width, height) = ImageBoundsHelper.GetScaledDimensions(
            pngBytes,
            defaultWidth: 240f,
            defaultHeight: 160f,
            scale: 0.45f,
            minWidth: 140f,
            maxWidth: 460f);

        const float maxHeight = 340f;
        if (height > maxHeight && height > 0f)
        {
            width *= maxHeight / height;
            height = maxHeight;
        }

        return (width, height);
    }

    internal static string BuildFloatingFallbackPrompt(
        string? validationWarning,
        bool hasExistingFormula,
        bool fromPaste = false)
    {
        var baseReason = string.IsNullOrWhiteSpace(validationWarning)
            ? "Excel cell formulas only support structures convertible to SMILES (single molecules and simple '>>' reactions)."
            : validationWarning!.Trim();

        var cellNote = hasExistingFormula
            ? "Your existing cell formula will remain unchanged."
            : "The active cell will remain unchanged.";

        var noChoice = fromPaste
            ? "• No — Cancel paste"
            : "• No — Return to Ketcher editor to adjust the structure";

        return $"{baseReason}\n\n" +
               "Insert as a Freeform 2D Picture (KET) floating on the worksheet instead?\n" +
               $"• Yes — Insert as a standalone 2D picture (preserves full KET layout, arrows, text, and R-groups). {cellNote}\n" +
               noChoice;
    }

    public static MSExcel.Shape? InsertFloating2DShape(
        MSExcel.Worksheet sheet,
        MSExcel.Range? anchorCell,
        string? ket,
        string? smiles,
        byte[] pngBytes,
        bool selectNew = true,
        string? style = null,
        string? highlight = null,
        float? overrideLeft = null,
        float? overrideTop = null)
    {
        float left = overrideLeft ?? 48f;
        float top = overrideTop ?? 48f;
        if (!overrideLeft.HasValue && !overrideTop.HasValue && anchorCell != null)
        {
            try
            {
                left = Math.Max(0f, Convert.ToSingle(anchorCell.Left));
                top = Math.Max(0f, Convert.ToSingle(anchorCell.Top));
            }
            catch { }
        }

        var (width, height) = ComputeFloating2DSize(pngBytes);
        var compactKet = !string.IsNullOrWhiteSpace(ket) ? StructureMetadata.CompactKet(ket) : null;
        var cleanSmiles = smiles?.Trim() ?? "";

        return TempFileScope.WithTempFile(pngBytes, "structure", "png", tempFile =>
        {
            var newShape = sheet.Shapes.AddPicture(
                Filename: tempFile,
                LinkToFile: MsoTriState.msoFalse,
                SaveWithDocument: MsoTriState.msoTrue,
                Left: left,
                Top: top,
                Width: width,
                Height: height);

            newShape.AlternativeText = StructureMetadata.FormatAlternativeText(compactKet, cleanSmiles);
            newShape.Title = StructureMetadata.FormatTitleWithStyle(cleanSmiles, style, highlight);
            try { newShape.Placement = MSExcel.XlPlacement.xlFreeFloating; } catch { }
            try { newShape.LockAspectRatio = MsoTriState.msoTrue; } catch { }
            if (selectNew)
                try { newShape.Select(); } catch { }
            return newShape;
        });
    }

    internal static void OpenFloating2DEditor(MSExcel.Application app, MSExcel.Worksheet sheet)
    {
        try
        {
            MSExcel.Range? anchorCell = null;
            float? overrideLeft = null;
            float? overrideTop = null;
            string initialStructure = "";

            var selectedShape = GetSelectedShape(app);
            if (selectedShape != null)
            {
                try
                {
                    overrideLeft = Math.Max(0f, Convert.ToSingle(selectedShape.Left));
                    overrideTop = Math.Max(0f, Convert.ToSingle(selectedShape.Top) + Convert.ToSingle(selectedShape.Height) + 16f);
                }
                catch { }
            }
            else
            {
                try
                {
                    if (app.ActiveCell is MSExcel.Range cell)
                    {
                        anchorCell = cell;
                        string cellFormula = Convert.ToString((object?)cell.Formula) ?? "";
                        if (!cellFormula.StartsWith("=", StringComparison.Ordinal))
                        {
                            var val = Convert.ToString((object?)cell.Value2);
                            initialStructure = KetcherResultHelper.ExtractPreloadForKetcher(val);
                        }
                    }
                }
                catch { }
            }

            using var form = KetcherForm.Rent("Canvas", initialStructure);
            var result = DialogHelper.ShowModalDialog(form, ExcelDnaUtil.WindowHandle);

            if (result == DialogResult.OK && (!string.IsNullOrWhiteSpace(form.ResultKet) || !string.IsNullOrWhiteSpace(form.ResultSmiles)))
            {
                var ket = form.ResultKet?.Trim();
                var smiles = form.ResultSmiles?.Trim() ?? "";
                if (string.IsNullOrWhiteSpace(smiles) && !MoleculeRenderer.HasRenderableKetContent(ket))
                    return;

                var pngBytes = KetcherResultHelper.ResolvePngBytes(form, ket, smiles);
                if (pngBytes == null || pngBytes.Length == 0) return;

                string? initialStyle = string.Equals(form.ResultBackground, "white", StringComparison.OrdinalIgnoreCase)
                    ? "bg=white"
                    : null;

                InsertFloating2DShape(sheet, anchorCell, ket, smiles, pngBytes, selectNew: true, style: initialStyle, overrideLeft: overrideLeft, overrideTop: overrideTop);
            }
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while inserting freeform 2D structure:\n" + ex.Message, ExcelDnaUtil.WindowHandle);
        }
    }

    public static void ReplaceShape(
        MSExcel.Shape oldShape,
        string? newKet,
        string? newSmiles,
        byte[] pngBytes,
        bool selectNew = true,
        string? style = null,
        string? highlight = null)
    {
        TempFileScope.WithTempFile(pngBytes, "structure", "png", tempFile =>
        {
            var sheet = (MSExcel.Worksheet)oldShape.Parent;
            var oldPlacement = oldShape.Placement;
            var (left, top, newWidth, newHeight) = ImageBoundsHelper.FitReplacementBounds(
                (float)oldShape.Left, (float)oldShape.Top, (float)oldShape.Width, (float)oldShape.Height, pngBytes);

            // Add-Then-Configure-Then-Delete: never lose the user's original shape if AddPicture fails.
            var newShape = sheet.Shapes.AddPicture(
                Filename: tempFile,
                LinkToFile: MsoTriState.msoFalse,
                SaveWithDocument: MsoTriState.msoTrue,
                Left: left,
                Top: top,
                Width: newWidth,
                Height: newHeight);

            newShape.AlternativeText = StructureMetadata.FormatAlternativeText(newKet, newSmiles);
            newShape.Title = StructureMetadata.FormatTitleWithStyle(newSmiles, style, highlight);
            newShape.Placement = oldPlacement;
            newShape.LockAspectRatio = MsoTriState.msoTrue;
            try { oldShape.Delete(); } catch { }
            if (selectNew)
                try { newShape.Select(); } catch { }
        });
    }

    /// <summary>
    /// Zero-Indigo fast check for use inside the Win32 mouse double-click hook thread.
    /// Avoids invoking native cheminformatics parsing while inside WH_MOUSE.
    /// </summary>
    internal static bool HasStructureMetadataFast(MSExcel.Shape shape)
    {
        string? alt = null;
        string? title = null;
        try { alt = shape.AlternativeText; } catch { }
        try { title = shape.Title; } catch { }

        if (StructureMetadata.IsMolstar(alt, title))
            return true;
        if (!string.IsNullOrWhiteSpace(StructureMetadata.ExtractStructure(alt, title)))
            return true;
        if (!string.IsNullOrWhiteSpace(title) && FloatingPictures.TryParseTitle(title, out _, out _))
            return true;
        return false;
    }

    public static string? ExtractStructure(MSExcel.Shape shape)
    {
        string? alt = null;
        string? title = null;
        try { alt = shape.AlternativeText; } catch { }
        try { title = shape.Title; } catch { }

        if (StructureMetadata.IsMolstar(alt, title))
        {
            var meta = MolstarSessionManager.ParseAltText(alt, title);
            return meta != null ? (!string.IsNullOrEmpty(meta.Pdb) ? meta.Pdb : "MOLSTAR") : "MOLSTAR";
        }

        var extracted = StructureMetadata.ExtractStructure(alt, title);
        if (!string.IsNullOrWhiteSpace(extracted))
            return extracted;

        if (!string.IsNullOrWhiteSpace(title) && FloatingPictures.TryParseTitle(title, out var key, out _) && IsLikelySmiles(key))
            return key;

        if (!string.IsNullOrWhiteSpace(alt) && IsLikelySmiles(alt!.Trim()))
            return alt.Trim();

        return null;
    }

    public static string? ExtractSmiles(MSExcel.Shape shape)
    {
        string? title = null;
        string? alt = null;
        try { title = shape.Title; } catch { }
        try { alt = shape.AlternativeText; } catch { }

        var extracted = StructureMetadata.ExtractSmiles(title, alt);
        if (!string.IsNullOrWhiteSpace(extracted))
            return extracted;

        if (!string.IsNullOrWhiteSpace(title) && FloatingPictures.TryParseTitle(title, out var key, out _) && IsLikelySmiles(key))
            return key;

        if (!string.IsNullOrWhiteSpace(alt) && IsLikelySmiles(alt!.Trim()))
            return alt.Trim();

        var structStr = ExtractStructure(shape);
        if (!string.IsNullOrWhiteSpace(structStr))
        {
            var smiles = MoleculeRenderer.TryConvertToSmiles(structStr);
            if (!string.IsNullOrWhiteSpace(smiles))
                return smiles;
        }

        return null;
    }

    public static string? ExtractSmilesFromCell(MSExcel.Range cell, bool allowPlainTextNameLookup = true)
    {
        try
        {
            if (cell == null) return null;
            if (IsMultiCellRange(cell))
            {
                try { cell = (MSExcel.Range)cell.Cells[1, 1]; } catch { }
            }

            string formula = Convert.ToString((object?)cell.Formula) ?? "";
            string val = Convert.ToString((object?)cell.Value2)?.Trim() ?? "";

            if (TryResolveFormulaArgument(cell, formula, out _, out var rawData, out _) && !string.IsNullOrEmpty(rawData))
            {
                var smiles = MoleculeRenderer.TryConvertToSmiles(rawData);
                return !string.IsNullOrEmpty(smiles) ? smiles : rawData;
            }

            if (!string.IsNullOrEmpty(val))
            {
                val = val.Trim().Trim('"', '\'');
                if (IsLikelySmiles(val))
                    return val;

                if (MoleculeRenderer.IsInchi(val))
                    return MoleculeRenderer.NormalizeInchi(val);

                if (MoleculeRenderer.IsCdxml(val))
                {
                    var smiles = MoleculeRenderer.TryConvertToSmiles(val);
                    if (!string.IsNullOrEmpty(smiles)) return smiles;
                }

                if (MoleculeRenderer.IsKet(val))
                {
                    var smiles = MoleculeRenderer.TryConvertToSmiles(val);
                    if (!string.IsNullOrEmpty(smiles)) return smiles;
                    return val;
                }

                // Check common drug / substance name (e.g. "Aspirin", "Ethanol")
                var resolvedSmiles = allowPlainTextNameLookup ? PubChemResolver.ResolveNameToSmiles(val) : null;
                if (!string.IsNullOrEmpty(resolvedSmiles))
                    return resolvedSmiles;
            }
        }
        catch { }

        return null;
    }

    public static string? ExtractKetFromCell(MSExcel.Range cell)
    {
        try
        {
            if (cell == null) return null;
            if (IsMultiCellRange(cell))
            {
                try { cell = (MSExcel.Range)cell.Cells[1, 1]; } catch { }
            }

            string formula = Convert.ToString((object?)cell.Formula) ?? "";
            string val = Convert.ToString((object?)cell.Value2) ?? "";

            if (TryResolveFormulaArgument(cell, formula, out _, out var rawData, out _) && !string.IsNullOrEmpty(rawData))
            {
                var ket = MoleculeRenderer.TryConvertToKet(rawData);
                return !string.IsNullOrEmpty(ket) ? ket : rawData;
            }

            if (!string.IsNullOrEmpty(val))
            {
                return MoleculeRenderer.TryConvertToKet(val);
            }
        }
        catch { }

        return null;
    }

    internal static List<MSExcel.Shape> GetSelectedShapes(MSExcel.Application app)
    {
        var shapes = new List<MSExcel.Shape>();
        try
        {
            var sel = app.Selection;
            if (sel == null || sel is MSExcel.Range) return shapes;

            if (sel is MSExcel.ShapeRange sr && sr.Count > 0)
            {
                for (int i = 1; i <= sr.Count; i++)
                    shapes.Add(sr.Item(i));
                return shapes;
            }
            if (sel is MSExcel.Shape s)
            {
                shapes.Add(s);
                return shapes;
            }

            try
            {
                var shapeRangeProp = sel!.GetType().InvokeMember("ShapeRange", System.Reflection.BindingFlags.GetProperty, null, sel, null) as MSExcel.ShapeRange;
                if (shapeRangeProp != null && shapeRangeProp.Count > 0)
                {
                    for (int i = 1; i <= shapeRangeProp.Count; i++)
                        shapes.Add(shapeRangeProp.Item(i));
                    return shapes;
                }
            }
            catch { }

            try
            {
                var nameVal = sel!.GetType().InvokeMember("Name", System.Reflection.BindingFlags.GetProperty, null, sel, null);
                string? name = Convert.ToString(nameVal);
                if (!string.IsNullOrEmpty(name) && app.ActiveSheet is MSExcel.Worksheet ws)
                    shapes.Add(ws.Shapes.Item(name!));
            }
            catch { }
        }
        catch { }
        return shapes;
    }

    internal static MSExcel.Shape? GetSelectedShape(MSExcel.Application app)
    {
        var selected = GetSelectedShapes(app);
        return selected.Count > 0 ? selected[0] : null;
    }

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

                if (!ExcelFormulaRewriter.TryBuildInCellEditWrite(
                        plan,
                        formula,
                        dataToWrite!,
                        CellImages.NativeImagesUnsupported,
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

    private static bool TryResolveFormulaArgument(
        MSExcel.Range cell,
        string formula,
        out MSExcel.Range targetCell,
        out string? rawData,
        out bool isLiteral)
    {
        targetCell = cell;
        rawData = null;
        isLiteral = false;

        if (string.IsNullOrEmpty(formula) ||
            (formula.IndexOf("SMILES", StringComparison.OrdinalIgnoreCase) < 0 &&
             formula.IndexOf("INCHI", StringComparison.OrdinalIgnoreCase) < 0 &&
             formula.IndexOf("NAME2", StringComparison.OrdinalIgnoreCase) < 0 &&
             formula.IndexOf("CAS2", StringComparison.OrdinalIgnoreCase) < 0))
        {
            return false;
        }

        // Support composed image formulas such as =SMILES2IMG(INCHI2SMILES(A2), "theme=bw"),
        // =SMILES2IMG(NAME2SMILES(A2)), or =SMILES2IMG(CAS2SMILES(A2)) for read-only Copy / Info / Style preview.
        if (ExcelFormulaRewriter.TryExtractTopLevelArgs(formula, out _, out var topArg1, out _, out _) &&
            ExcelFormulaRewriter.TryUnwrapNestedBridgeCall(topArg1, out var bridgeFunc, out var innerArg))
        {
            string? innerRaw = null;
            if (innerArg.StartsWith("\"", StringComparison.Ordinal))
            {
                innerRaw = ParseFormulaStringExpression(innerArg).Trim();
            }
            else
            {
                try
                {
                    var sheet = (MSExcel.Worksheet)cell.Parent;
                    var app = (MSExcel.Application)sheet.Application;
                    var refCell = ResolveSingleRefCell(app, sheet, innerArg);
                    innerRaw = (Convert.ToString(refCell.Value2) ?? "").Trim();
                }
                catch
                {
                    try
                    {
                        var sheet = (MSExcel.Worksheet)cell.Parent;
                        innerRaw = EvaluateExcelArgAsString(sheet, innerArg);
                    }
                    catch { }
                }
            }

            if (!string.IsNullOrWhiteSpace(innerRaw))
            {
                if (bridgeFunc.Equals("CAS2SMILES", StringComparison.OrdinalIgnoreCase))
                    rawData = PubChemResolver.ResolveCasToSmiles(innerRaw!) ?? innerRaw;
                else if (bridgeFunc.Equals("NAME2SMILES", StringComparison.OrdinalIgnoreCase))
                    rawData = PubChemResolver.ResolveNameToSmiles(innerRaw!) ?? innerRaw;
                else
                    rawData = MoleculeRenderer.TryConvertToSmiles(innerRaw!) ?? innerRaw;
            }
            return true;
        }

        var match = FormulaRefPattern.Match(formula);
        if (!match.Success) return false;

        if (match.Groups["literal"].Success)
        {
            isLiteral = true;
            rawData = ParseFormulaStringExpression(match.Groups["literal"].Value).Trim();
        }
        else if (match.Groups["ref"].Success)
        {
            var refAddr = match.Groups["ref"].Value;
            try
            {
                var sheet = (MSExcel.Worksheet)cell.Parent;
                var app = (MSExcel.Application)sheet.Application;
                MSExcel.Range refCell = ResolveSingleRefCell(app, sheet, refAddr);
                targetCell = refCell;
                rawData = (Convert.ToString(refCell.Value2) ?? "").Trim();
            }
            catch
            {
                targetCell = cell;
            }
        }

        if (!string.IsNullOrWhiteSpace(rawData))
        {
            if (formula.IndexOf("CAS2", StringComparison.OrdinalIgnoreCase) >= 0)
                rawData = PubChemResolver.ResolveCasToSmiles(rawData) ?? rawData;
            else if (formula.IndexOf("NAME2", StringComparison.OrdinalIgnoreCase) >= 0)
                rawData = PubChemResolver.ResolveNameToSmiles(rawData) ?? rawData;
        }

        return true;
    }

    /// <summary>
    /// Formats a string as a valid Excel formula string expression.
    /// Splits payloads longer than 240 characters into concatenated "..."&amp;"..." chunks to comply
    /// with Excel's 255-character per-literal limit while enforcing Excel's 8,192-character formula cap.
    /// </summary>
    internal static bool TryBuildFormulaStringExpression(string data, out string expression, bool showWarning = true)
    {
        const int maxChunkRawLength = 240;
        const int maxExpressionLength = 8000;

        if (data.Length <= maxChunkRawLength)
        {
            expression = "\"" + data.Replace("\"", "\"\"") + "\"";
            return expression.Length <= maxExpressionLength;
        }

        var sb = new System.Text.StringBuilder(data.Length + (data.Length / maxChunkRawLength) * 4 + 16);
        int offset = 0;
        while (offset < data.Length)
        {
            if (offset > 0) sb.Append('&');
            int len = Math.Min(maxChunkRawLength, data.Length - offset);
            sb.Append('"');
            sb.Append(data.Substring(offset, len).Replace("\"", "\"\""));
            sb.Append('"');
            offset += len;
        }

        expression = sb.ToString();
        if (expression.Length <= maxExpressionLength) return true;

        if (showWarning)
        {
            DialogHelper.ShowWarning(
                "The molecular structure exceeds Excel's 8,192-character formula limit.\nConsider simplifying the structure or referencing another cell.",
                ExcelDnaUtil.WindowHandle);
        }
        return false;
    }

    internal static string ParseFormulaStringExpression(string literalExpression)
    {
        if (string.IsNullOrEmpty(literalExpression)) return "";
        var sb = new System.Text.StringBuilder(literalExpression.Length);
        foreach (Match m in FormulaStringChunkPattern.Matches(literalExpression))
            sb.Append(m.Groups[1].Value.Replace("\"\"", "\""));
        return sb.ToString();
    }

    private static MSExcel.Range ResolveSingleRefCell(MSExcel.Application app, MSExcel.Worksheet sheet, string refAddr)
    {
        var refCell = refAddr.Contains("!") ? (MSExcel.Range)app.Range[refAddr] : (MSExcel.Range)sheet.Range[refAddr];
        return IsMultiCellRange(refCell) ? (MSExcel.Range)refCell.Cells[1, 1] : refCell;
    }

    internal static bool IsLikelySmiles(string text)
        => MoleculeRenderer.IsLikelySmiles(text);
}
