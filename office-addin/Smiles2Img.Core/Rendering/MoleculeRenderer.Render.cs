using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using com.epam.indigo;

namespace Smiles2Img.Rendering;

public static partial class MoleculeRenderer
{
    public static byte[] Render(string smiles, bool color = true, string? transform = null, string? background = null)
        => Render(smiles, new RenderOptions { Color = color, Transform = transform, Background = background });

    public static byte[] Render(string smiles, RenderOptions options)
        => RenderCore(smiles, options, "png");

    public static byte[]? RenderKet(string ket, RenderOptions? options = null)
        => RenderKetCore(ket, options, "png");

    private static void ConfigureRendererOptions(Indigo indigo, RenderOptions options, string outputFormat, bool enableLayoutOptions)
    {
        indigo.setOption("render-output-format", outputFormat);
        indigo.setOption("render-bond-length", options.EffectiveBondLength);
        int margin = options.EffectiveMarginPx;
        indigo.setOption("render-margins", margin, margin);
        indigo.setOption("render-relative-thickness", options.EffectiveThickness);
        indigo.setOption("render-bond-spacing", options.EffectiveBondSpacingPercent / 100.0);
        indigo.setOption("render-center-double-bond-when-stereo-adjacent", options.CenterDoubleBondWhenStereoAdjacent);
        indigo.setOption("aromaticity-model", "generic");
        // Dark pastel CPK uses render-coloring=false + Data S-group atom colors so Carbon labels (CH3/C) stay crisp white.
        indigo.setOption("render-coloring", options.Theme == ColorTheme.Color);
        indigo.setOption("render-atom-color-property", options.DarkPastelPalette ? DarkAtomColorProperty : "");
        indigo.setOption("render-atom-ids-visible", options.AtomNumbers ? "true" : "false");
        indigo.setOption("render-atom-bond-ids-from-one", "true");
        indigo.setOption("render-cip-visible", options.StereoLabels);
        indigo.setOption("render-stereo-style", options.EnhancedStereo ? "ext" : "none");
        indigo.setOption("render-highlight-color-enabled", false);
        indigo.setOption("render-highlight-color", 0.92f, 0.18f, 0.18f);
        indigo.setOption("render-highlight-thickness-enabled", false);
        indigo.setOption("render-label-mode", "hetero");

        if (enableLayoutOptions)
        {
            indigo.setOption("smart-layout", "true");
            indigo.setOption("layout-orientation", "horizontal");
        }

        ApplyBackground(indigo, options.Background);
        ApplyBaseColor(indigo, options);
    }

    private static void ApplyLabelMode(Indigo indigo, RenderOptions options, int atomCount)
    {
        var mode = options.CarbonMode switch
        {
            CarbonLabelMode.All => "all",
            CarbonLabelMode.Methyl => "terminal-hetero",
            CarbonLabelMode.Skeletal => "hetero",
            _ => atomCount <= 4 ? "terminal-hetero" : "hetero"
        };
        indigo.setOption("render-label-mode", mode);
    }

    private enum IndigoRenderInputMode
    {
        /// <summary>SMILES / InChI input requiring dearomatize + 2D auto-layout and strict transform error propagation.</summary>
        SmilesAutoLayout = 0,
        /// <summary>Pre-laid-out KET / Molfile input preserving existing 2D coordinates and tolerating non-validation transform failures.</summary>
        KetPreserveCoordinates = 1
    }

    private static byte[] RenderCore(string smiles, RenderOptions options, string outputFormat)
        => RenderCore(smiles, options, outputFormat, capturePreviewMap: false, out _);

    private static byte[] RenderCore(
        string smiles,
        RenderOptions options,
        string outputFormat,
        bool capturePreviewMap,
        out InteractivePreviewMap? previewMap)
    {
        previewMap = null;
        options ??= new RenderOptions();
        using var lease = BorrowSession();
        var session = lease.Session;
        var indigo = session.Indigo;

        ConfigureRendererOptions(indigo, options, outputFormat, enableLayoutOptions: true);

        var normalized = Normalize(smiles);
        if (IsReactionSmiles(normalized))
        {
            IndigoObject rxn = ParseReaction(indigo, normalized, out var totalAtoms);
            return RenderLoadedIndigoObject(
                session, rxn, isReaction: true, precomputedAtomCount: totalAtoms,
                options, IndigoRenderInputMode.SmilesAutoLayout, capturePreviewMap: false, out previewMap);
        }

        IndigoObject molecule = Parse(session, normalized);
        return RenderLoadedIndigoObject(
            session, molecule, isReaction: false, precomputedAtomCount: null,
            options, IndigoRenderInputMode.SmilesAutoLayout, capturePreviewMap, out previewMap);
    }

    private static byte[]? RenderKetCore(string ket, RenderOptions? options, string outputFormat)
        => RenderKetCore(ket, options, outputFormat, capturePreviewMap: false, out _);

    private static byte[]? RenderKetCore(
        string ket,
        RenderOptions? options,
        string outputFormat,
        bool capturePreviewMap,
        out InteractivePreviewMap? previewMap)
    {
        previewMap = null;
        if (string.IsNullOrWhiteSpace(ket)) return null;
        var cleanKet = CleanKet(ket);
        options ??= new RenderOptions();
        using var lease = BorrowSession();
        var session = lease.Session;
        var indigo = session.Indigo;

        ConfigureRendererOptions(indigo, options, outputFormat, enableLayoutOptions: false);

        IndigoObject? obj = null;
        var isReaction = false;
        try
        {
            obj = indigo.loadMolecule(cleanKet);
        }
        catch
        {
            try
            {
                obj = indigo.loadReaction(cleanKet);
                isReaction = true;
            }
            catch { }
        }

        if (obj == null) return null;

        return RenderLoadedIndigoObject(
            session, obj, isReaction, precomputedAtomCount: null,
            options, IndigoRenderInputMode.KetPreserveCoordinates, capturePreviewMap && !isReaction, out previewMap);
    }

    /// <summary>
    /// Shared post-load 2D rendering pipeline for single molecules, reaction SMILES, and KET canvases:
    /// optional layout -> CIP reload -> substructure highlight -> unfold H -> scaffold alignment ->
    /// rotation/flip transform -> E/Z bond labels -> dark pastel CPK coloring -> carbon label mode -> buffer render.
    /// Always disposes <paramref name="obj"/> (including any reloaded CIP object).
    /// </summary>
    private static byte[] RenderLoadedIndigoObject(
        IndigoSession session,
        IndigoObject obj,
        bool isReaction,
        int? precomputedAtomCount,
        RenderOptions options,
        IndigoRenderInputMode inputMode,
        bool capturePreviewMap,
        out InteractivePreviewMap? previewMap)
    {
        previewMap = null;
        var indigo = session.Indigo;
        var renderer = session.Renderer;
        bool applyLayout = inputMode == IndigoRenderInputMode.SmilesAutoLayout;
        bool swallowNonValidationTransformErrors = inputMode == IndigoRenderInputMode.KetPreserveCoordinates;
        try
        {
            int atomCount = precomputedAtomCount ?? 0;
            if (!precomputedAtomCount.HasValue)
            {
                try { atomCount = isReaction ? CountReactionAtoms(obj) : obj.countAtoms(); } catch { }
            }

            if (applyLayout)
            {
                obj.dearomatize();
                obj.layout();
            }

            string? cipKetJson = null;
            if (options.StereoLabels)
                obj = ReloadWithCipDescriptors(indigo, obj, isReaction, out cipKetJson);

            HashSet<int>? highlightedAtoms = null;
            Dictionary<int, HashSet<int>>? highlightedByComp = null;
            if (options.HighlightQueries.Count > 0)
            {
                if (isReaction)
                    highlightedByComp = ApplySubstructureHighlightToReaction(session, obj, options);
                else
                    highlightedAtoms = ApplySubstructureHighlight(session, obj, options);
            }

            if (options.UnfoldHydrogens)
            {
                try { obj.unfoldHydrogens(); } catch { }
            }

            try
            {
                if (!string.IsNullOrWhiteSpace(options.AlignScaffold))
                {
                    if (isReaction) ApplyScaffoldAlignmentToReaction(session, obj, options.AlignScaffold);
                    else ApplyScaffoldAlignment(session, obj, options.AlignScaffold);
                }
                if (!string.IsNullOrWhiteSpace(options.Transform))
                {
                    if (isReaction) ApplyTransformToReaction(obj, options.Transform);
                    else ApplyTransform(obj, options.Transform);
                }
            }
            catch (InvalidSmilesException) { throw; }
            catch
            {
                if (!swallowNonValidationTransformErrors) throw;
            }

            if (options.StereoLabels && !string.IsNullOrEmpty(cipKetJson))
                ApplyBondEzLabels(obj, isReaction, cipKetJson!);

            if (options.DarkPastelPalette)
            {
                if (isReaction)
                    ApplyDarkPastelColorsToReaction(obj, highlightedByComp);
                else
                    ApplyDarkPastelColors(obj, highlightedAtoms);
            }

            ApplyLabelMode(indigo, options, atomCount);
            byte[] bytes = renderer.renderToBuffer(obj);
            if (capturePreviewMap && !isReaction && bytes.Length > 0)
                previewMap = InteractivePreviewMap.CaptureFromRenderedObject(session, obj, highlightedAtoms, options, bytes);
            return bytes;
        }
        finally
        {
            try { obj.Dispose(); } catch { }
        }
    }

    internal static int CountReactionAtoms(IndigoObject rxn)
    {
        int total = 0;
        IndigoIter.ForEach(rxn.iterateMolecules(), component => total += component.countAtoms());
        return total;
    }

    public static string? RenderSvg(string? rawInput, RenderOptions? options = null)
    {
        var input = StripStructurePrefixes(rawInput, out _);
        if (string.IsNullOrWhiteSpace(input)) return null;
        options ??= RenderOptions.Default;

        if (HasCdxPrefix(input))
        {
            if (TryConvertCdxBase64ToKetAndSmiles(input, out var cdxKet, out var cdxSmiles))
            {
                var target = !string.IsNullOrWhiteSpace(cdxKet) ? cdxKet : cdxSmiles;
                if (!string.IsNullOrWhiteSpace(target))
                    return RenderSvg(target, options);
            }
            return null;
        }

        if (IsCdxml(input))
        {
            if (TryConvertCdxmlToKetAndSmiles(input, out var cdxmlKet, out var cdxmlSmiles))
            {
                var target = !string.IsNullOrWhiteSpace(cdxmlKet) ? cdxmlKet : cdxmlSmiles;
                if (!string.IsNullOrWhiteSpace(target))
                    return RenderSvg(target, options);
            }
            return null;
        }

        if (IsKet(input))
        {
            try
            {
                var bytes = RenderKetCore(input, options, "svg");
                if (bytes != null && bytes.Length > 0)
                    return Encoding.UTF8.GetString(bytes);
            }
            catch { }
            return null;
        }

        if (IsMolBlock(input))
        {
            if (StructureConverter.TryConvertMolBlockToKetAndSmiles(input, out var molKet, out var molSmiles))
            {
                var target = !string.IsNullOrWhiteSpace(molKet) ? molKet : molSmiles;
                if (!string.IsNullOrWhiteSpace(target))
                    return RenderSvg(target, options);
            }
            return null;
        }

        try
        {
            var bytes = RenderCore(input, options, "svg");
            if (bytes != null && bytes.Length > 0)
                return Encoding.UTF8.GetString(bytes);
        }
        catch { }

        try
        {
            var bytes = RenderKetCore(input, options, "svg");
            if (bytes != null && bytes.Length > 0)
                return Encoding.UTF8.GetString(bytes);
        }
        catch { }

        return null;
    }

    public static bool TryRenderStructure(string? rawInput, RenderOptions? options, out byte[]? pngBytes, out string? ket, out string? smiles)
        => TryRenderStructure(rawInput, options, out pngBytes, out ket, out smiles, out _);

    public static bool TryRenderStructure(string? rawInput, RenderOptions? options, out byte[]? pngBytes, out string? ket, out string? smiles, out string? errorMessage)
        => TryRenderStructureCore(rawInput, options, capturePreviewMap: false, out pngBytes, out ket, out smiles, out _, out errorMessage);

    /// <summary>
    /// Renders a structure PNG together with a pixel-exact <see cref="InteractivePreviewMap"/> (for single molecules)
    /// so <c>StyleEditorDialog</c> can support live mouse click, double-click ring, and drag-box highlighting.
    /// </summary>
    public static bool TryRenderInteractivePreview(
        string? rawInput,
        RenderOptions? options,
        out byte[]? pngBytes,
        out InteractivePreviewMap? previewMap,
        out string? errorMessage)
        => TryRenderStructureCore(rawInput, options, capturePreviewMap: true, out pngBytes, out _, out _, out previewMap, out errorMessage);

    private static bool TryRenderStructureCore(
        string? rawInput,
        RenderOptions? options,
        bool capturePreviewMap,
        out byte[]? pngBytes,
        out string? ket,
        out string? smiles,
        out InteractivePreviewMap? previewMap,
        out string? errorMessage)
    {
        pngBytes = null;
        ket = null;
        smiles = null;
        previewMap = null;
        errorMessage = null;

        var input = StripStructurePrefixes(rawInput, out var embeddedSmiles);
        if (string.IsNullOrWhiteSpace(input)) return false;

        options ??= RenderOptions.Default;

        // 0. Check if input is binary ChemDraw CDX (CDX:<base64>) or ChemDraw XML (CDXML)
        if (HasCdxPrefix(input) || IsCdxml(input))
        {
            bool converted = HasCdxPrefix(input)
                ? TryConvertCdxBase64ToKetAndSmiles(input, out var chemDrawKet, out var chemDrawSmiles)
                : TryConvertCdxmlToKetAndSmiles(input, out chemDrawKet, out chemDrawSmiles);

            if (converted)
            {
                if (!string.IsNullOrWhiteSpace(chemDrawKet))
                {
                    try
                    {
                        pngBytes = RenderKetCore(chemDrawKet!, options, "png", capturePreviewMap, out previewMap);
                        if (pngBytes != null && pngBytes.Length > 0)
                        {
                            ket = chemDrawKet;
                            smiles = !string.IsNullOrWhiteSpace(embeddedSmiles) ? embeddedSmiles : (chemDrawSmiles ?? "");
                            return true;
                        }
                    }
                    catch (InvalidSmilesException ex) { errorMessage = ex.Message; return false; }
                    catch { }
                }

                if (!string.IsNullOrWhiteSpace(chemDrawSmiles))
                {
                    try
                    {
                        pngBytes = RenderCore(chemDrawSmiles!, options, "png", capturePreviewMap, out previewMap);
                        if (pngBytes != null && pngBytes.Length > 0)
                        {
                            ket = chemDrawKet;
                            smiles = chemDrawSmiles;
                            return true;
                        }
                    }
                    catch (InvalidSmilesException ex) { errorMessage = ex.Message; return false; }
                    catch { }
                }
            }
            return false;
        }

        // 1. Check if input is KET JSON
        if (IsKet(input))
        {
            try
            {
                pngBytes = RenderKetCore(input, options, "png", capturePreviewMap, out previewMap);
                if (pngBytes != null && pngBytes.Length > 0)
                {
                    ket = input;
                    smiles = !string.IsNullOrWhiteSpace(embeddedSmiles)
                        ? embeddedSmiles
                        : (TryConvertToSmiles(input) ?? "");
                    return true;
                }
            }
            catch (InvalidSmilesException ex) { errorMessage = ex.Message; return false; }
            catch { }
        }

        // 1.5. Check if input is an MDL Molfile / RXN block (e.g. decoded from Windows clipboard MDLCT)
        if (IsMolBlock(input))
        {
            if (StructureConverter.TryConvertMolBlockToKetAndSmiles(input, out var molKet, out var molSmiles))
            {
                if (!string.IsNullOrWhiteSpace(molKet))
                {
                    try
                    {
                        pngBytes = RenderKetCore(molKet!, options, "png", capturePreviewMap, out previewMap);
                        if (pngBytes != null && pngBytes.Length > 0)
                        {
                            ket = molKet;
                            smiles = !string.IsNullOrWhiteSpace(embeddedSmiles) ? embeddedSmiles : (molSmiles ?? "");
                            return true;
                        }
                    }
                    catch (InvalidSmilesException ex) { errorMessage = ex.Message; return false; }
                    catch { }
                }

                if (!string.IsNullOrWhiteSpace(molSmiles))
                {
                    try
                    {
                        pngBytes = RenderCore(molSmiles!, options, "png", capturePreviewMap, out previewMap);
                        if (pngBytes != null && pngBytes.Length > 0)
                        {
                            ket = molKet;
                            smiles = molSmiles;
                            return true;
                        }
                    }
                    catch (InvalidSmilesException ex) { errorMessage = ex.Message; return false; }
                    catch { }
                }
            }
            return false;
        }

        // 2. Try standard SMILES / InChI / Reaction SMILES rendering
        try
        {
            pngBytes = RenderCore(input, options, "png", capturePreviewMap, out previewMap);
            if (pngBytes != null && pngBytes.Length > 0)
            {
                smiles = IsInchi(input) ? (TryConvertToSmiles(input) ?? NormalizeInchi(input)) : Normalize(input);
                return true;
            }
        }
        catch (InvalidSmilesException ex)
        {
            errorMessage = ex.Message;
            if (ex.Message.IndexOf("highlight", StringComparison.OrdinalIgnoreCase) >= 0 ||
                ex.Message.IndexOf("align", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                return false;
            }
        }
        catch { }

        // 3. Fallback for non-standard canvases via RenderKet
        try
        {
            pngBytes = RenderKetCore(input, options, "png", capturePreviewMap, out previewMap);
            if (pngBytes != null && pngBytes.Length > 0)
            {
                smiles = TryConvertToSmiles(input) ?? input;
                return true;
            }
        }
        catch (InvalidSmilesException ex) { errorMessage = ex.Message; }
        catch { }

        return false;
    }

    private static void ApplyBackground(Indigo indigo, string? background)
    {
        if (ColorHelper.TryGetRgb(background, out var r, out var g, out var b))
            indigo.setOption("render-background-color", r, g, b);
        else
            indigo.setOption("render-background-color", -1.0, -1.0, -1.0); // transparent
    }

    private static void ApplyBaseColor(Indigo indigo, RenderOptions options)
    {
        double r = 0.0, g = 0.0, b = 0.0;
        var ink = options.BaseColor;
        if (string.IsNullOrWhiteSpace(ink) && options.Theme is ColorTheme.Dark or ColorTheme.DarkMono)
            ink = "white";

        if (!string.IsNullOrWhiteSpace(ink) && ColorHelper.TryGetRgb(ink, out var rr, out var gg, out var bb))
        {
            r = rr;
            g = gg;
            b = bb;
        }

        indigo.setOption("render-base-color", r, g, b);
        indigo.setOption("render-data-sgroup-color", r, g, b);
    }
}
