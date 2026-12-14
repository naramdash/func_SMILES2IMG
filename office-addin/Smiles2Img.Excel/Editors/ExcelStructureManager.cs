using System;
using ExcelDna.Integration;
using ExcelDna.Logging;
using Smiles2Img.Network;
using Smiles2Img.Office;
using Smiles2Img.UI;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel.Editors;

/// <summary>
/// Manages Excel event hooks, ribbon/context-menu commands, Ketcher 2D editing,
/// Paste Structure, Style Presets, Style Editor, and clipboard exports.
/// </summary>
public static partial class ExcelStructureManager
{
    private static ThreadMouseDoubleClickHook? mouseHook;
    private static bool isEditing;
    private static MSExcel.Application? events;

    internal static void Attach()
    {
        try
        {
            if (events != null || mouseHook != null) Detach();
            events = (MSExcel.Application)ExcelDnaUtil.Application;
            events.SheetBeforeDoubleClick += OnSheetBeforeDoubleClick;
            mouseHook = new ThreadMouseDoubleClickHook(TryHandleMouseDoubleClick, "EXCEL7");
        }
        catch (Exception ex)
        {
            LogDisplay.WriteLine("ExcelStructureManager attach failed: " + ex.Message);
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
        if (!AddIn.IsOpen || isEditing || app == null) return false;
        try
        {
            var targetShape = GetSelectedShape(app);
            // Zero-Indigo fast metadata check inside Win32 mouse hook callback; full Indigo validation runs in QueueAsMacro.
            if (targetShape != null && HasStructureMetadataFast(targetShape))
            {
                isEditing = true;
                ExcelAsyncUtil.QueueAsMacro(() =>
                {
                    try
                    {
                        if (!AddIn.IsOpen) return;
                        EditShape(app, targetShape);
                    }
                    finally { isEditing = false; }
                });
                return true;
            }
        }
        catch { }
        return false;
    }

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Insert / Edit Structure")]
    public static void OpenKetcherCommand()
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
            OpenEditor(sheet, activeCell.Address);
        }
        catch (Exception ex)
        {
            LogDisplay.WriteLine("ExcelStructureManager command error: " + ex.Message);
        }
    }

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Insert / Edit In-cell")]
    public static void OpenCellFormulaKetcherCommand()
    {
        try
        {
            var app = (MSExcel.Application)ExcelDnaUtil.Application;
            if (app.ActiveCell is not MSExcel.Range activeCell || app.ActiveSheet is not MSExcel.Worksheet sheet)
            {
                DialogHelper.ShowInfo("No active Excel worksheet cell found.", ExcelDnaUtil.WindowHandle);
                return;
            }

            OpenEditor(sheet, activeCell.Address);
        }
        catch (Exception ex)
        {
            LogDisplay.WriteLine("ExcelStructureManager cell formula command error: " + ex.Message);
        }
    }

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Insert / Edit Float")]
    public static void OpenFloating2DKetcherCommand()
    {
        try
        {
            var app = (MSExcel.Application)ExcelDnaUtil.Application;
            var targetShape = GetSelectedShape(app);
            if (targetShape != null)
            {
                string? alt = null;
                string? title = null;
                try { alt = targetShape.AlternativeText; } catch { }
                try { title = targetShape.Title; } catch { }

                if (!StructureMetadata.IsMolstar(alt, title) && !string.IsNullOrEmpty(ExtractStructure(targetShape)))
                {
                    EditShape(app, targetShape);
                    return;
                }
            }

            if (app.ActiveSheet is not MSExcel.Worksheet sheet)
            {
                DialogHelper.ShowInfo("No active Excel worksheet found.", ExcelDnaUtil.WindowHandle);
                return;
            }

            OpenFloating2DEditor(app, sheet);
        }
        catch (Exception ex)
        {
            LogDisplay.WriteLine("ExcelStructureManager floating 2D command error: " + ex.Message);
        }
    }

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Edit Structure")]
    public static void EditSelectedMoleculeCommand()
    {
        try
        {
            var app = (MSExcel.Application)ExcelDnaUtil.Application;
            EditSelectedMolecule(app);
        }
        catch (Exception ex)
        {
            LogDisplay.WriteLine("ExcelStructureManager edit error: " + ex.Message);
        }
    }

    [ExcelCommand(Name = "ToggleOnlineLookupOnCommand", MenuName = "func_SMILES2IMG", MenuText = "Enable Online Lookup")]
    public static void ToggleOnlineLookupOnCommand()
    {
        NetworkPolicyManager.SetOnlineLookupEnabled(true);
    }

    [ExcelCommand(Name = "ToggleOnlineLookupOffCommand", MenuName = "func_SMILES2IMG", MenuText = "Disable Online Lookup (Offline Mode)")]
    public static void ToggleOnlineLookupOffCommand()
    {
        NetworkPolicyManager.SetOnlineLookupEnabled(false);
    }

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Insert 3D Structure (Mol*)")]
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

    [ExcelCommand(MenuName = "func_SMILES2IMG", MenuText = "Edit 3D Structure (Mol*)")]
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
}
