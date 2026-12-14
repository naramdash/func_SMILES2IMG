using System;
using System.Windows.Forms;
using Smiles2Img.Editors;
using Smiles2Img.UI;
using Smiles2Img.Office;
using MsoTriState = Microsoft.Office.Core.MsoTriState;
using MSPowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace Smiles2Img.PowerPoint;

public static partial class PowerPointStructureManager
{
    public static void InsertMolstarStructure(MSPowerPoint.Application app)
    {
        try
        {
            var sel = app.ActiveWindow?.Selection;
            if (sel != null && sel.Type == MSPowerPoint.PpSelectionType.ppSelectionShapes && sel.ShapeRange.Count > 0)
            {
                var targetShape = sel.ShapeRange[1];
                if (StructureMetadata.IsMolstar(targetShape.AlternativeText, targetShape.Title))
                {
                    EditSelectedMolstar(app, targetShape);
                    return;
                }
            }

            var slide = EnsureActiveSlide(app);
            if (slide == null)
            {
                DialogHelper.ShowInfo(
                    "No active slide found.\nPlease select a slide to insert the 3D structure first.",
                    GetHwnd(app));
                return;
            }

            string initialPdb = "";
            try
            {
                GetSelectedShapeOrText(app, out _, out var selText);
                initialPdb = MolstarSessionManager.ExtractInitialPdbTarget(selText);
            }
            catch { }

            MolstarSessionManager.ShowInsertDialog(
                "PowerPoint",
                initialPdb,
                GetHwnd(app),
                form => ApplyMolstarInsert(app, slide, form));
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while opening Mol* 3D Viewer:\n" + ex.Message, GetHwnd(app));
        }
    }

    public static void EditSelectedMolstar(MSPowerPoint.Application app, MSPowerPoint.Shape? targetShape = null)
    {
        try
        {
            if (targetShape == null)
            {
                var sel = app.ActiveWindow?.Selection;
                if (sel == null || sel.Type != MSPowerPoint.PpSelectionType.ppSelectionShapes || sel.ShapeRange.Count == 0)
                {
                    DialogHelper.ShowInfo(
                        "No 3D molecular structure selected.\nPlease select a Mol* structure shape or 3D model first.",
                        GetHwnd(app));
                    return;
                }

                targetShape = sel.ShapeRange[1];
            }

            var shape = targetShape;
            MolstarSessionManager.ShowEditDialog(
                "PowerPoint",
                shape.AlternativeText,
                shape.Title,
                () => GetOwnerPresentation(shape, app),
                GetHwnd(app),
                "The selected object is not a Mol* 3D structure object.",
                (form, meta) => ApplyMolstarReplace(app, shape, form, meta));
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while editing Mol* 3D structure:\n" + ex.Message, GetHwnd(app));
        }
    }

    private static MSPowerPoint.Presentation? GetOwnerPresentation(MSPowerPoint.Shape? shape, MSPowerPoint.Application app)
    {
        try
        {
            if (shape?.Parent is MSPowerPoint.Slide s && s.Parent is MSPowerPoint.Presentation p)
                return p;
        }
        catch { }
        try { return app.ActivePresentation; } catch { return null; }
    }

    private static void ApplyMolstarInsert(MSPowerPoint.Application app, MSPowerPoint.Slide slide, MolstarForm form)
    {
        var ownerPres = (slide.Parent as MSPowerPoint.Presentation) ?? app.ActivePresentation;
        var meta = MolstarSessionManager.BuildAndPersistMetadata(ownerPres, form);

        float slideWidth = 960f, slideHeight = 540f;
        try
        {
            slideWidth = app.ActivePresentation.PageSetup.SlideWidth;
            slideHeight = app.ActivePresentation.PageSetup.SlideHeight;
        }
        catch { }

        MSPowerPoint.Shape? newShape = TryAddMolstar3DModel(
            slide,
            meta,
            form,
            Math.Max(50f, (slideWidth - 320f) / 2f),
            Math.Max(50f, (slideHeight - 320f) / 2f),
            320f,
            320f);

        if (newShape == null && form.ResultImageBytes != null && form.ResultImageBytes.Length > 0)
        {
            newShape = TempFileScope.WithTempFile(form.ResultImageBytes, $"molstar_{meta.Id}", "png", tempPng =>
            {
                var (width, height) = ImageBoundsHelper.GetScaledDimensions(form.ResultImageBytes, 320f, 240f, scale: 0.85f);
                float left = Math.Max(50f, (slideWidth - width) / 2f);
                float top = Math.Max(50f, (slideHeight - height) / 2f);

                return slide.Shapes.AddPicture(
                    FileName: tempPng,
                    LinkToFile: MsoTriState.msoFalse,
                    SaveWithDocument: MsoTriState.msoTrue,
                    Left: left,
                    Top: top,
                    Width: width,
                    Height: height);
            });
        }

        if (newShape != null)
        {
            ApplyMolstarShapeMetadata(newShape, meta);
            newShape.Select();
        }
    }

    private static void ApplyMolstarReplace(MSPowerPoint.Application app, MSPowerPoint.Shape oldShape, MolstarForm form, MolstarMetadata oldMeta)
    {
        var slide = (MSPowerPoint.Slide)oldShape.Parent;
        var ownerPres = (slide.Parent as MSPowerPoint.Presentation) ?? app.ActivePresentation;
        var meta = MolstarSessionManager.BuildReplacementMetadata(form, oldMeta);

        float oldLeft = oldShape.Left;
        float oldTop = oldShape.Top;
        float oldWidth = oldShape.Width;
        float oldHeight = oldShape.Height;

        // Add-Then-Configure-Then-Delete: never lose the original shape if insertion fails.
        MSPowerPoint.Shape? newShape = TryAddMolstar3DModel(
            slide,
            meta,
            form,
            oldLeft,
            oldTop,
            oldWidth,
            oldHeight);

        if (newShape == null && form.ResultImageBytes != null && form.ResultImageBytes.Length > 0)
        {
            newShape = TempFileScope.WithTempFile(form.ResultImageBytes, $"molstar_{meta.Id}", "png", tempPng =>
            {
                var (left, top, newWidth, newHeight) = ImageBoundsHelper.FitReplacementBounds(
                    oldLeft, oldTop, oldWidth, oldHeight, form.ResultImageBytes);

                return slide.Shapes.AddPicture(
                    FileName: tempPng,
                    LinkToFile: MsoTriState.msoFalse,
                    SaveWithDocument: MsoTriState.msoTrue,
                    Left: left,
                    Top: top,
                    Width: newWidth,
                    Height: newHeight);
            });
        }

        if (newShape != null)
        {
            MolstarSessionManager.CommitReplacement(ownerPres, form, meta,
                () => ApplyMolstarShapeMetadata(newShape, meta), () => newShape.Delete(), () => oldShape.Delete());
            newShape.Select();
        }
    }

    private static MSPowerPoint.Shape? TryAddMolstar3DModel(
        MSPowerPoint.Slide slide,
        MolstarMetadata meta,
        MolstarForm form,
        float left,
        float top,
        float width,
        float height) =>
        MolstarSessionManager.TryAdd3DModelShape(meta, form, tempGlb =>
        {
            dynamic shapes = slide.Shapes;
            return (MSPowerPoint.Shape)shapes.Add3DModel(tempGlb, MsoTriState.msoFalse, MsoTriState.msoTrue, left, top, width, height);
        });

    private static void ApplyMolstarShapeMetadata(MSPowerPoint.Shape shape, MolstarMetadata meta)
    {
        shape.AlternativeText = MolstarSessionManager.FormatAltText(meta);
        shape.Title = MolstarSessionManager.FormatTitle(meta.Pdb);
        try { shape.LockAspectRatio = MsoTriState.msoTrue; } catch { }
        try { shape.Tags.Add("MOLSTAR", meta.Id); } catch { }
        try { shape.Tags.Add("PDB", meta.Pdb); } catch { }
    }
}
