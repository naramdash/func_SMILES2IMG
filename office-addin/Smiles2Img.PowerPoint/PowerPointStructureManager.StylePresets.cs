using System;
using System.Collections;
using System.Collections.Generic;
using Smiles2Img.Office;
using Smiles2Img.UI;
using MSPowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace Smiles2Img.PowerPoint;

public static partial class PowerPointStructureManager
{
    private static void Collect2DShapes(
        IEnumerable shapes,
        List<(MSPowerPoint.Shape Shape, string RawStructure, string Smiles, string? ExistingStyle, string? ExistingHl)> output,
        bool stopAtFirst = false)
    {
        foreach (MSPowerPoint.Shape s in shapes)
        {
            var meta = ReadShapeMetadata(s);
            if (meta.IsMolstar) continue;
            var raw = meta.ResolveStructure();
            if (!string.IsNullOrEmpty(raw))
            {
                output.Add((s, raw!, meta.ResolveSmiles() ?? "", meta.ResolveStyle(), meta.ResolveHighlight()));
                if (stopAtFirst) break;
            }
        }
    }

    public static void OpenStyleEditor(MSPowerPoint.Application app)
    {
        try
        {
            if (app.Presentations.Count == 0)
            {
                DialogHelper.ShowInfo("No active PowerPoint presentation found.", GetHwnd(app));
                return;
            }

            var selectedShapes = new List<(MSPowerPoint.Shape Shape, string RawStructure, string Smiles, string? ExistingStyle, string? ExistingHl)>();
            try
            {
                var sel = app.ActiveWindow?.Selection;
                if (sel != null && sel.Type == MSPowerPoint.PpSelectionType.ppSelectionShapes && sel.ShapeRange.Count > 0)
                    Collect2DShapes(sel.ShapeRange, selectedShapes);
            }
            catch { }

            int selCount = selectedShapes.Count;
            string? previewStructure = selCount > 0 ? selectedShapes[0].RawStructure : null;
            string? initialStyle = selCount > 0 ? selectedShapes[0].ExistingStyle : null;
            string? initialHl = selCount > 0 ? selectedShapes[0].ExistingHl : null;

            if (previewStructure == null)
            {
                var firstDeck = new List<(MSPowerPoint.Shape Shape, string RawStructure, string Smiles, string? ExistingStyle, string? ExistingHl)>();
                foreach (MSPowerPoint.Slide slide in app.ActivePresentation.Slides)
                {
                    Collect2DShapes(slide.Shapes, firstDeck, stopAtFirst: true);
                    if (firstDeck.Count > 0)
                    {
                        (_, previewStructure, _, initialStyle, initialHl) = firstDeck[0];
                        break;
                    }
                }
            }

            var req = new StyleEditorRequest
            {
                HostApp = "PowerPoint",
                PreviewStructure = previewStructure,
                InitialStyle = initialStyle,
                InitialHighlight = initialHl,
                HasSelection = selCount > 0,
                IsMultiSelection = selCount > 1,
                SelectionScopeLabel = selCount > 0 ? $"Selected shape(s) ({selCount})" : "Selected shape(s)",
                AllScopeLabel = "Entire presentation deck",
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

    public static void ApplyStylePreset(MSPowerPoint.Application app, StylePreset preset)
        => ApplyStylePreset(app, preset.Style, preset.Label);

    public static void ApplyStylePreset(MSPowerPoint.Application app, string style, string presetLabel)
        => ApplyStyleCore(app, style, highlightOverride: null, presetLabel: presetLabel, mergeMode: StyleMergeMode.QuickPreset, forceAll: false);

    private static void ApplyStyleCore(
        MSPowerPoint.Application app,
        string style,
        string? highlightOverride,
        string presetLabel,
        StyleMergeMode mergeMode,
        bool forceAll)
    {
        try
        {
            if (app.Presentations.Count == 0)
            {
                MoleculeNotification.NotifyWarning(StylePresets.NotificationTitle, "No active PowerPoint presentation found.");
                return;
            }

            var shapesToUpdate = new List<(MSPowerPoint.Shape Shape, string RawStructure, string Smiles, string? ExistingStyle, string? ExistingHl)>();
            bool hasShapeSelection = false;

            if (!forceAll)
            {
                try
                {
                    var sel = app.ActiveWindow?.Selection;
                    if (sel != null && sel.Type == MSPowerPoint.PpSelectionType.ppSelectionShapes && sel.ShapeRange.Count > 0)
                    {
                        hasShapeSelection = true;
                        Collect2DShapes(sel.ShapeRange, shapesToUpdate);
                    }
                }
                catch { }
            }

            if (!hasShapeSelection)
            {
                foreach (MSPowerPoint.Slide slide in app.ActivePresentation.Slides)
                    Collect2DShapes(slide.Shapes, shapesToUpdate);
            }

            if (shapesToUpdate.Count > 0)
            {
                try { app.StartNewUndoEntry(); } catch { }
            }

            var batch = new StyleBatchRenderer(style, highlightOverride, mergeMode);
            int updated = 0;
            foreach (var (s, raw, smiles, existingStyle, existingHl) in shapesToUpdate)
            {
                try
                {
                    if (!batch.TryRender(raw, existingStyle, existingHl, out var rendered))
                        continue;
                    ReplaceShape(
                        s,
                        rendered.Ket ?? (raw.TrimStart().StartsWith("{", StringComparison.Ordinal) ? raw : null),
                        !string.IsNullOrEmpty(smiles) ? smiles : (rendered.Smiles ?? ""),
                        rendered.PngBytes,
                        selectNew: false,
                        style: rendered.MinimalStyle,
                        highlight: rendered.EffectiveHighlight);
                    updated++;
                }
                catch { }
            }

            if (updated > 0)
                MoleculeNotification.NotifyInfo(StylePresets.NotificationTitle, $"Updated {updated} structure(s) to {presetLabel}");
            else if (hasShapeSelection)
                MoleculeNotification.NotifyWarning(StylePresets.NotificationTitle, "No 2D SMILES/KET structures found in the selected shape(s).");
            else
                MoleculeNotification.NotifyWarning(StylePresets.NotificationTitle, "No SMILES/KET structures found in the active presentation.");
        }
        catch (Exception ex)
        {
            MoleculeNotification.NotifyWarning(StylePresets.NotificationTitle, "Error applying style preset: " + ex.Message);
        }
    }
}
