using System;
using System.Windows.Forms;
using ExcelDna.Integration;
using Microsoft.Office.Core;
using Smiles2Img.Editors;
using Smiles2Img.UI;
using Smiles2Img.Office;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel.Editors;

/// <summary>
/// Manages embedded Mol* 3D macromolecular viewer interactions, floating 3D model (.glb)
/// and 2D picture (.png) insertion, in-place re-editing, and session persistence in Microsoft Excel.
/// </summary>
public static class ExcelMolstarManager
{
    public static void InsertMolstarStructure(MSExcel.Application app)
    {
        try
        {
            var shape = ExcelStructureManager.GetSelectedShape(app);
            if (shape != null && StructureMetadata.IsMolstar(shape.AlternativeText, shape.Title))
            {
                EditSelectedMolstar(app, shape);
                return;
            }

            if (app.ActiveSheet is not MSExcel.Worksheet sheet)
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
                if (app.ActiveCell is MSExcel.Range cell)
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

    public static void EditSelectedMolstar(MSExcel.Application app, MSExcel.Shape? targetShape = null)
    {
        try
        {
            if (targetShape == null)
            {
                targetShape = ExcelStructureManager.GetSelectedShape(app);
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

    private static MSExcel.Workbook? GetOwnerWorkbook(MSExcel.Shape shape, MSExcel.Application app)
    {
        try
        {
            if (shape.Parent is MSExcel.Worksheet ws && ws.Parent is MSExcel.Workbook wb)
                return wb;
        }
        catch { }
        try { return app.ActiveWorkbook; } catch { return null; }
    }

    private static void ApplyMolstarInsert(MSExcel.Application app, MSExcel.Worksheet sheet, MolstarForm form)
    {
        var ownerWb = (sheet.Parent as MSExcel.Workbook) ?? app.ActiveWorkbook;
        var meta = MolstarSessionManager.BuildAndPersistMetadata(ownerWb, form);

        float left = 100f, top = 100f;
        try
        {
            if (app.ActiveCell is MSExcel.Range cell)
            {
                left = Convert.ToSingle(cell.Left);
                top = Convert.ToSingle(cell.Top);
            }
        }
        catch { }

        MSExcel.Shape? newShape = TryAddMolstar3DModel(sheet, meta, form, left, top, 320f, 320f);
        if (newShape == null && form.ResultImageBytes != null && form.ResultImageBytes.Length > 0)
        {
            var (imgW, imgH) = ImageBoundsHelper.GetScaledDimensions(form.ResultImageBytes, 320f, 240f, scale: 0.85f);
            newShape = AddMolstarPicture(sheet, meta, form.ResultImageBytes, left, top, imgW, imgH);
        }

        if (newShape != null)
        {
            ApplyShapeMetadata(newShape, meta);
            newShape.Select();
        }
    }

    private static void ApplyMolstarReplace(MSExcel.Application app, MSExcel.Shape oldShape, MolstarForm form, MolstarMetadata oldMeta)
    {
        var sheet = (MSExcel.Worksheet)oldShape.Parent;
        var ownerWb = (sheet.Parent as MSExcel.Workbook) ?? app.ActiveWorkbook;
        var meta = MolstarSessionManager.BuildReplacementMetadata(form, oldMeta);

        float left = Convert.ToSingle(oldShape.Left);
        float top = Convert.ToSingle(oldShape.Top);
        float width = Convert.ToSingle(oldShape.Width);
        float height = Convert.ToSingle(oldShape.Height);
        var oldPlacement = oldShape.Placement;

        // Add-Then-Configure-Then-Delete: never lose the user's existing shape if insertion fails.
        MSExcel.Shape? newShape = TryAddMolstar3DModel(sheet, meta, form, left, top, width, height);
        if (newShape == null && form.ResultImageBytes != null && form.ResultImageBytes.Length > 0)
        {
            (left, top, width, height) = ImageBoundsHelper.FitReplacementBounds(left, top, width, height, form.ResultImageBytes);
            newShape = AddMolstarPicture(sheet, meta, form.ResultImageBytes, left, top, width, height);
        }

        if (newShape != null)
        {
            MolstarSessionManager.CommitReplacement(ownerWb, form, meta, () =>
            {
                ApplyShapeMetadata(newShape, meta);
                newShape.Placement = oldPlacement;
            }, () => newShape.Delete(), () => oldShape.Delete());
            newShape.Select();
        }
    }

    private static MSExcel.Shape? TryAddMolstar3DModel(
        MSExcel.Worksheet sheet, MolstarMetadata meta, MolstarForm form, float left, float top, float width, float height) =>
        MolstarSessionManager.TryAdd3DModelShape(meta, form, tempGlb =>
        {
            dynamic shapes = sheet.Shapes;
            return (MSExcel.Shape)shapes.Add3DModel(tempGlb, MsoTriState.msoFalse, MsoTriState.msoTrue, left, top, width, height);
        });

    private static MSExcel.Shape AddMolstarPicture(
        MSExcel.Worksheet sheet, MolstarMetadata meta, byte[] pngBytes, float left, float top, float width, float height) =>
        TempFileScope.WithTempFile(pngBytes, $"molstar_{meta.Id}", "png", tempPng =>
            sheet.Shapes.AddPicture(
                Filename: tempPng,
                LinkToFile: MsoTriState.msoFalse,
                SaveWithDocument: MsoTriState.msoTrue,
                Left: left,
                Top: top,
                Width: width,
                Height: height));

    private static void ApplyShapeMetadata(MSExcel.Shape shape, MolstarMetadata meta)
    {
        shape.AlternativeText = MolstarSessionManager.FormatAltText(meta);
        shape.Title = MolstarSessionManager.FormatTitle(meta.Pdb);
        try { shape.Placement = MSExcel.XlPlacement.xlMoveAndSize; } catch { }
        try { shape.LockAspectRatio = MsoTriState.msoTrue; } catch { }
    }
}
