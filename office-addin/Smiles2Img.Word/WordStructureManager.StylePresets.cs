using System;
using System.Collections;
using System.Collections.Generic;
using Smiles2Img.Office;
using Smiles2Img.UI;
using MSWord = Microsoft.Office.Interop.Word;

namespace Smiles2Img.Word;

public static partial class WordStructureManager
{
    private static void Collect2DGraphics<T>(
        IEnumerable items,
        Func<T, (string? Alt, string? Title)> readMeta,
        List<(T Item, string RawStructure, string? ExistingStyle, string? ExistingHl)> output,
        bool stopAtFirst = false)
    {
        foreach (object obj in items)
        {
            if (obj is not T item) continue;
            try
            {
                var (alt, title) = readMeta(item);
                if (StructureMetadata.IsMolstar(alt, title))
                    continue;
                var raw = ExtractStructure(alt, title);
                if (!string.IsNullOrEmpty(raw))
                {
                    output.Add((item, raw!, StructureMetadata.ExtractStyle(title, alt), StructureMetadata.ExtractHighlight(title, alt)));
                    if (stopAtFirst) break;
                }
            }
            catch { }
        }
    }

    public static void OpenStyleEditor(MSWord.Application app)
    {
        try
        {
            if (app.Documents.Count == 0 || app.ActiveDocument == null)
            {
                DialogHelper.ShowInfo("No active Word document found.", GetHwnd(app));
                return;
            }

            var doc = app.ActiveDocument;
            var sel = app.Selection;
            int selCount = 0;
            string? previewStructure = null;
            string? initialStyle = null;
            string? initialHl = null;

            if (sel != null)
            {
                var selInline = new List<(MSWord.InlineShape, string, string?, string?)>();
                var selFloat = new List<(MSWord.Shape, string, string?, string?)>();
                Collect2DGraphics<MSWord.InlineShape>(sel.InlineShapes, s => (s.AlternativeText, s.Title), selInline);
                Collect2DGraphics<MSWord.Shape>(sel.ShapeRange, s => (s.AlternativeText, s.Title), selFloat);
                selCount = selInline.Count + selFloat.Count;
                if (selInline.Count > 0)
                    (_, previewStructure, initialStyle, initialHl) = selInline[0];
                else if (selFloat.Count > 0)
                    (_, previewStructure, initialStyle, initialHl) = selFloat[0];
            }

            if (previewStructure == null)
            {
                var firstInline = new List<(MSWord.InlineShape, string, string?, string?)>();
                Collect2DGraphics<MSWord.InlineShape>(doc.InlineShapes, s => (s.AlternativeText, s.Title), firstInline, stopAtFirst: true);
                if (firstInline.Count > 0)
                {
                    (_, previewStructure, initialStyle, initialHl) = firstInline[0];
                }
                else
                {
                    var firstFloat = new List<(MSWord.Shape, string, string?, string?)>();
                    Collect2DGraphics<MSWord.Shape>(doc.Shapes, s => (s.AlternativeText, s.Title), firstFloat, stopAtFirst: true);
                    if (firstFloat.Count > 0)
                        (_, previewStructure, initialStyle, initialHl) = firstFloat[0];
                }
            }

            var req = new StyleEditorRequest
            {
                HostApp = "Word",
                PreviewStructure = previewStructure,
                InitialStyle = initialStyle,
                InitialHighlight = initialHl,
                HasSelection = selCount > 0,
                IsMultiSelection = selCount > 1,
                SelectionScopeLabel = selCount > 0 ? $"Selected structures ({selCount})" : "Selected structures",
                AllScopeLabel = "Entire Word document",
                DefaultApplyToAll = selCount == 0
            };

            var res = StyleEditorDialog.ShowModal(req, GetHwnd(app));
            if (res == null) return;

            ApplyStyleCore(
                app,
                res.Style,
                res.Highlight,
                presetLabel: string.IsNullOrWhiteSpace(res.Style) ? "Standard Color" : res.Style,
                mergeMode: res.PreservePerItemGeometry ? StyleMergeMode.PreservePerItemGeometry : StyleMergeMode.OverwriteAll,
                forceAll: res.ApplyToAll);
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("Error opening Style Editor:\n" + ex.Message, GetHwnd(app));
        }
    }

    public static int ApplyStylePreset(MSWord.Application app, StylePreset preset)
        => ApplyStylePreset(app, preset.Style, preset.Label);

    public static int ApplyStylePreset(MSWord.Application app, string style, string presetLabel = "Preset")
        => ApplyStyleCore(app, style, highlightOverride: null, presetLabel: presetLabel, mergeMode: StyleMergeMode.QuickPreset, forceAll: false);

    private static int ApplyStyleCore(
        MSWord.Application app,
        string style,
        string? highlightOverride,
        string presetLabel,
        StyleMergeMode mergeMode,
        bool forceAll)
    {
        int updated = 0;
        try
        {
            if (app.Documents.Count == 0 || app.ActiveDocument == null)
                return 0;

            var doc = app.ActiveDocument;
            var sel = app.Selection;
            bool useSelection = !forceAll && sel != null && (sel.InlineShapes.Count > 0 || sel.ShapeRange.Count > 0);

            var inlineList = new List<(MSWord.InlineShape Shape, string RawStructure, string? ExistingStyle, string? ExistingHl)>();
            Collect2DGraphics<MSWord.InlineShape>(
                useSelection ? sel!.InlineShapes : doc.InlineShapes,
                s => (s.AlternativeText, s.Title),
                inlineList);

            var floatList = new List<(MSWord.Shape Shape, string RawStructure, string? ExistingStyle, string? ExistingHl)>();
            Collect2DGraphics<MSWord.Shape>(
                useSelection ? (IEnumerable)sel!.ShapeRange : doc.Shapes,
                s => (s.AlternativeText, s.Title),
                floatList);

            if (inlineList.Count > 0 || floatList.Count > 0)
            {
                var batch = new StyleBatchRenderer(style, highlightOverride, mergeMode);
                var prevScreen = app.ScreenUpdating;
                bool undoStarted = false;
                try
                {
                    app.ScreenUpdating = false;
                    try
                    {
                        app.UndoRecord.StartCustomRecord($"func_SMILES2IMG Style Presets ({presetLabel})");
                        undoStarted = true;
                    }
                    catch { }

                    void ApplyToList<T>(
                        List<(T Shape, string RawStructure, string? ExistingStyle, string? ExistingHl)> list,
                        Action<T, StyleBatchRenderResult> replace)
                    {
                        foreach (var (s, raw, existingStyle, existingHl) in list)
                        {
                            try
                            {
                                if (!batch.TryRender(raw, existingStyle, existingHl, out var rendered))
                                    continue;
                                replace(s, rendered);
                                updated++;
                            }
                            catch { }
                        }
                    }

                    ApplyToList(inlineList, (s, r) =>
                        ReplaceInlineShape(s, r.Ket, r.Smiles ?? "", r.PngBytes, selectNew: false, style: r.MinimalStyle, highlight: r.EffectiveHighlight));
                    ApplyToList(floatList, (s, r) =>
                        ReplaceShape(s, r.Ket, r.Smiles ?? "", r.PngBytes, selectNew: false, style: r.MinimalStyle, highlight: r.EffectiveHighlight));
                }
                finally
                {
                    if (undoStarted)
                    {
                        try { app.UndoRecord.EndCustomRecord(); } catch { }
                    }
                    try { app.ScreenUpdating = prevScreen; } catch { }
                }
            }

            if (updated > 0)
                MoleculeNotification.NotifyInfo(StylePresets.NotificationTitle, $"Updated {updated} structure(s) to {presetLabel}");
            else
                MoleculeNotification.NotifyWarning(StylePresets.NotificationTitle, "No SMILES structures found in the active document.");
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning(StylePresets.NotificationTitle, "Error applying style preset: " + ex.Message);
        }
        return updated;
    }
}
