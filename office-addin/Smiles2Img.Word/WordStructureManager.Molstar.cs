using System;
using System.Windows.Forms;
using Smiles2Img.Editors;
using Smiles2Img.UI;
using Smiles2Img.Office;
using MSWord = Microsoft.Office.Interop.Word;

namespace Smiles2Img.Word;

public static partial class WordStructureManager
{
    public static void InsertMolstarStructure(MSWord.Application app)
    {
        try
        {
            var sel = app.Selection;
            if (sel != null)
            {
                if (sel.InlineShapes.Count > 0 && StructureMetadata.IsMolstar(sel.InlineShapes[1].AlternativeText, sel.InlineShapes[1].Title))
                {
                    EditSelectedMolstar(app);
                    return;
                }
                if (sel.ShapeRange.Count > 0 && StructureMetadata.IsMolstar(sel.ShapeRange[1].AlternativeText, sel.ShapeRange[1].Title))
                {
                    EditSelectedMolstar(app);
                    return;
                }
            }

            if (app.Documents.Count == 0)
            {
                app.Documents.Add();
            }

            string initialPdb = "";
            try
            {
                GetSelectionTexts(app, out _, out _, out var selText);
                initialPdb = MolstarSessionManager.ExtractInitialPdbTarget(selText);
            }
            catch { }

            MolstarSessionManager.ShowInsertDialog(
                "Word",
                initialPdb,
                GetHwnd(app),
                form => ApplyMolstarInsert(app, form));
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while opening Mol* 3D Viewer:\n" + ex.Message, GetHwnd(app));
        }
    }

    public static void EditSelectedMolstar(MSWord.Application app)
    {
        try
        {
            var sel = app.Selection;
            TryGetSelectedGraphic(sel, out var targetInline, out var targetShape, out var altText, out var title);

            MolstarSessionManager.ShowEditDialog(
                "Word",
                altText,
                title,
                () => GetOwnerDocument(targetInline, targetShape, app),
                GetHwnd(app),
                "The selected object is not a Mol* 3D structure object.\nPlease select a Mol* structure image or 3D model first.",
                (form, meta) =>
                {
                    if (targetInline != null)
                        ApplyMolstarReplaceInline(app, targetInline, form, meta);
                    else if (targetShape != null)
                        ApplyMolstarReplaceShape(app, targetShape, form, meta);
                });
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("An error occurred while editing Mol* 3D structure:\n" + ex.Message, GetHwnd(app));
        }
    }

    private static void ApplyMolstarInsert(MSWord.Application app, MolstarForm form)
    {
        var meta = MolstarSessionManager.BuildAndPersistMetadata(app.Documents.Count > 0 ? app.ActiveDocument : null, form);
        var (inlineShapes, range) = ResolveInsertTarget(app);
        dynamic? newShape = TryAddMolstarInline3DModel(
            () => inlineShapes,
            range,
            meta,
            form);

        if (newShape is null && form.ResultImageBytes is { Length: > 0 } imageBytes)
        {
            newShape = TempFileScope.WithTempFile(imageBytes, $"molstar_{meta.Id}", "png", tempPng =>
            {
                var shape = inlineShapes.AddPicture(
                    FileName: tempPng,
                    LinkToFile: false,
                    SaveWithDocument: true);

                var (w, h) = ImageBoundsHelper.GetScaledDimensions(imageBytes, 320f, 240f, scale: 0.85f);
                shape.Width = w;
                shape.Height = h;
                return (dynamic)shape;
            });
        }

        FinalizeMolstarShape(newShape, meta);
    }

    private static MSWord.Document? GetOwnerDocument(MSWord.InlineShape? inlineShape, MSWord.Shape? shape, MSWord.Application app)
    {
        try
        {
            if (shape?.Parent is MSWord.Document docFromShape) return docFromShape;
            if (inlineShape?.Range?.Document is MSWord.Document docFromInline) return docFromInline;
        }
        catch { }
        try { return app.Documents.Count > 0 ? app.ActiveDocument : null; } catch { return null; }
    }

    private static void ApplyMolstarReplaceInline(MSWord.Application app, MSWord.InlineShape oldShape, MolstarForm form, MolstarMetadata oldMeta)
    {
        var ownerDoc = GetOwnerDocument(oldShape, null, app);
        var meta = MolstarSessionManager.BuildReplacementMetadata(form, oldMeta);
        var oldWidth = oldShape.Width;
        var range = oldShape.Range.Duplicate;
        range.Collapse(MSWord.WdCollapseDirection.wdCollapseEnd);

        dynamic? newShape = TryAddMolstarInline3DModel(
            () => range.InlineShapes,
            range,
            meta,
            form);

        if (newShape is null && form.ResultImageBytes is { Length: > 0 } imageBytes)
        {
            newShape = TempFileScope.WithTempFile(imageBytes, $"molstar_{meta.Id}", "png", tempPng =>
            {
                var shape = range.InlineShapes.AddPicture(
                    FileName: tempPng,
                    LinkToFile: false,
                    SaveWithDocument: true,
                    Range: range);

                var (_, h) = ImageBoundsHelper.GetScaledDimensions(imageBytes, oldWidth, oldWidth, minWidth: oldWidth, maxWidth: oldWidth);
                shape.Width = oldWidth;
                shape.Height = h;
                return (dynamic)shape;
            });
        }

        if (newShape is not null)
        {
            CommitMolstarReplacement(ownerDoc, form, meta, (object)newShape, () => oldShape.Delete());
        }
    }

    private static void ApplyMolstarReplaceShape(MSWord.Application app, MSWord.Shape oldShape, MolstarForm form, MolstarMetadata oldMeta)
    {
        var doc = (MSWord.Document)oldShape.Parent;
        var meta = MolstarSessionManager.BuildReplacementMetadata(form, oldMeta);
        float oldLeft = oldShape.Left;
        float oldTop = oldShape.Top;
        float oldWidth = oldShape.Width;
        float oldHeight = oldShape.Height;

        // Add-Then-Configure-Then-Delete: never lose the original shape if insertion fails.
        dynamic? newShape = MolstarSessionManager.TryAdd3DModelShape<object>(meta, form, tempGlb =>
        {
            dynamic shapes = doc.Shapes;
            return (object)shapes.Add3DModel(tempGlb, false, true, oldLeft, oldTop, oldWidth, oldHeight);
        });

        if (newShape is null && form.ResultImageBytes is { Length: > 0 } imageBytes)
        {
            newShape = TempFileScope.WithTempFile(imageBytes, $"molstar_{meta.Id}", "png", tempPng =>
            {
                var (left, top, w, h) = ImageBoundsHelper.FitReplacementBounds(oldLeft, oldTop, oldWidth, oldHeight, imageBytes);
                return (dynamic)doc.Shapes.AddPicture(
                    FileName: tempPng,
                    LinkToFile: false,
                    SaveWithDocument: true,
                    Left: left,
                    Top: top,
                    Width: w,
                    Height: h);
            });
        }

        if (newShape is not null)
        {
            CommitMolstarReplacement(doc, form, meta, (object)newShape, () => oldShape.Delete());
        }
    }

    private static void CommitMolstarReplacement(MSWord.Document? doc, MolstarForm form,
        MolstarMetadata meta, object shape, Action deleteOld)
    {
        dynamic newShape = shape;
        MolstarSessionManager.CommitReplacement(doc, form, meta,
            () => ApplyMolstarShapeMetadata(newShape, meta), () => newShape.Delete(), deleteOld);
        try { newShape.Select(); } catch { }
    }

    private static dynamic? TryAddMolstarInline3DModel(Func<MSWord.InlineShapes> getInlineShapes, MSWord.Range anchorRange, MolstarMetadata meta, MolstarForm form) =>
        MolstarSessionManager.TryAdd3DModelShape<object>(meta, form, tempGlb =>
        {
            dynamic inlineShapes = getInlineShapes();
            return (object)inlineShapes.Add3DModel(tempGlb, false, true, anchorRange);
        });

    private static void FinalizeMolstarShape(dynamic? newShape, MolstarMetadata meta)
    {
        if (newShape != null)
        {
            ApplyMolstarShapeMetadata(newShape, meta);
            newShape.Select();
        }
    }

    private static void ApplyMolstarShapeMetadata(dynamic shape, MolstarMetadata meta)
    {
        shape.AlternativeText = MolstarSessionManager.FormatAltText(meta);
        shape.Title = MolstarSessionManager.FormatTitle(meta.Pdb);
        LockShapeAspectRatio(shape);
    }
}
