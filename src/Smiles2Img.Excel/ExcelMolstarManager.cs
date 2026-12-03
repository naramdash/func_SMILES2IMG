using System;
using System.Windows.Forms;
using ExcelDna.Integration;
using Microsoft.Office.Core;
using Smiles2Img.Editor;
using Smiles2Img.Rendering;
using Excel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img;

/// <summary>
/// Manages embedded Mol* 3D macromolecular viewer interactions, floating 3D model (.glb)
/// and 2D picture (.png) insertion, in-place re-editing, and session persistence in Microsoft Excel.
/// </summary>
public static class ExcelMolstarManager
{
    public static void InsertMolstarStructure(Excel.Application app)
    {
        try
        {
            var shape = KetcherEditor.GetSelectedShape(app);
            if (shape != null && StructureMetadata.IsMolstar(shape.AlternativeText, shape.Title))
            {
                EditSelectedMolstar(app, shape);
                return;
            }

            if (app.ActiveSheet is not Excel.Worksheet sheet)
            {
                DialogHelper.ShowInfo(
                    "No active worksheet found.\nPlease open a worksheet to insert the 3D structure first.",
                    ExcelDnaUtil.WindowHandle);
                return;
            }

            // Check if active cell contains a PDB ID or structure path
            string initialPdb = "";
            try
            {
                if (app.ActiveCell is Excel.Range cell)
                {
                    initialPdb = MolstarSessionManager.ExtractInitialPdbTarget(Convert.ToString((object?)cell.Value2));
                }
            }
            catch { }

            MolstarSessionManager.ShowInsertDialog(
                "Excel Worksheet",
                initialPdb,
                ExcelDnaUtil.WindowHandle,
                form => ApplyMolstarInsert(app, sheet, form));
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while opening Mol* 3D Viewer:\n" + ex.Message, ExcelDnaUtil.WindowHandle);
        }
    }

    public static void EditSelectedMolstar(Excel.Application app, Excel.Shape? targetShape = null)
    {
        try
        {
            if (targetShape == null)
            {
                targetShape = KetcherEditor.GetSelectedShape(app);
                if (targetShape == null)
                {
                    DialogHelper.ShowInfo(
                        "No 3D molecular structure selected.\nPlease select a Mol* structure shape or 3D model first.",
                        ExcelDnaUtil.WindowHandle);
                    return;
                }
            }

            var shape = targetShape;
            MolstarSessionManager.ShowEditDialog(
                "Excel Worksheet",
                shape.AlternativeText,
                shape.Title,
                () => GetOwnerWorkbook(shape, app),
                ExcelDnaUtil.WindowHandle,
                "The selected object is not a Mol* 3D structure object.",
                (form, meta) => ApplyMolstarReplace(app, shape, form, meta));
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while editing Mol* 3D structure:\n" + ex.Message, ExcelDnaUtil.WindowHandle);
        }
    }

    private static Excel.Workbook? GetOwnerWorkbook(Excel.Shape shape, Excel.Application app)
    {
        try
        {
            if (shape.Parent is Excel.Worksheet ws && ws.Parent is Excel.Workbook wb)
                return wb;
        }
        catch { }
        try { return app.ActiveWorkbook; } catch { return null; }
    }

    private static void ApplyMolstarInsert(Excel.Application app, Excel.Worksheet sheet, MolstarForm form)
    {
        var ownerWb = (sheet.Parent as Excel.Workbook) ?? app.ActiveWorkbook;
        var meta = MolstarSessionManager.BuildAndPersistMetadata(ownerWb, form);

        float left = 100f, top = 100f;
        try
        {
            if (app.ActiveCell is Excel.Range cell)
            {
                left = Convert.ToSingle(cell.Left);
                top = Convert.ToSingle(cell.Top);
            }
        }
        catch { }

        Excel.Shape? newShape = TryAddMolstar3DModel(sheet, meta, form, left, top, 320f, 320f);
        if (newShape == null && form.ResultImageBytes != null && form.ResultImageBytes.Length > 0)
        {
            var (imgW, imgH) = StructureMetadata.GetScaledDimensions(form.ResultImageBytes, 320f, 240f, scale: 0.85f);
            newShape = AddMolstarPicture(sheet, meta, form.ResultImageBytes, left, top, imgW, imgH);
        }

        if (newShape != null)
        {
            ApplyShapeMetadata(newShape, meta);
            newShape.Select();
        }
    }

    private static void ApplyMolstarReplace(Excel.Application app, Excel.Shape oldShape, MolstarForm form, MolstarMetadata oldMeta)
    {
        var sheet = (Excel.Worksheet)oldShape.Parent;
        var ownerWb = (sheet.Parent as Excel.Workbook) ?? app.ActiveWorkbook;
        var meta = MolstarSessionManager.BuildAndPersistMetadata(ownerWb, form, oldMeta.Id);

        float left = Convert.ToSingle(oldShape.Left);
        float top = Convert.ToSingle(oldShape.Top);
        float width = Convert.ToSingle(oldShape.Width);
        float height = Convert.ToSingle(oldShape.Height);
        var oldPlacement = oldShape.Placement;

        // Add-Then-Configure-Then-Delete: never lose the user's existing shape if insertion fails.
        Excel.Shape? newShape = TryAddMolstar3DModel(sheet, meta, form, left, top, width, height);
        if (newShape == null && form.ResultImageBytes != null && form.ResultImageBytes.Length > 0)
        {
            (left, top, width, height) = StructureMetadata.FitReplacementBounds(left, top, width, height, form.ResultImageBytes);
            newShape = AddMolstarPicture(sheet, meta, form.ResultImageBytes, left, top, width, height);
        }

        if (newShape != null)
        {
            ApplyShapeMetadata(newShape, meta);
            newShape.Placement = oldPlacement;
            try { oldShape.Delete(); } catch { }
            newShape.Select();
        }
    }

    private static Excel.Shape? TryAddMolstar3DModel(
        Excel.Worksheet sheet, MolstarMetadata meta, MolstarForm form, float left, float top, float width, float height) =>
        MolstarSessionManager.TryAdd3DModelShape(meta, form, tempGlb =>
        {
            dynamic shapes = sheet.Shapes;
            return (Excel.Shape)shapes.Add3DModel(tempGlb, MsoTriState.msoFalse, MsoTriState.msoTrue, left, top, width, height);
        });

    private static Excel.Shape AddMolstarPicture(
        Excel.Worksheet sheet, MolstarMetadata meta, byte[] pngBytes, float left, float top, float width, float height) =>
        StructureMetadata.WithTempFile(pngBytes, $"molstar_{meta.Id}", "png", tempPng =>
            sheet.Shapes.AddPicture(
                Filename: tempPng,
                LinkToFile: MsoTriState.msoFalse,
                SaveWithDocument: MsoTriState.msoTrue,
                Left: left,
                Top: top,
                Width: width,
                Height: height));

    private static void ApplyShapeMetadata(Excel.Shape shape, MolstarMetadata meta)
    {
        try { shape.AlternativeText = MolstarSessionManager.FormatAltText(meta); } catch { }
        try { shape.Title = MolstarSessionManager.FormatTitle(meta.Pdb); } catch { }
        try { shape.Placement = Excel.XlPlacement.xlMoveAndSize; } catch { }
        try { shape.LockAspectRatio = MsoTriState.msoTrue; } catch { }
    }
}
