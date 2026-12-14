using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Web.Script.Serialization;
using com.epam.indigo;

namespace Smiles2Img.Rendering;

public static partial class MoleculeRenderer
{
    private const string DarkAtomColorProperty = "s2i_dark_color";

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
        var session = GetSession();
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
        var session = GetSession();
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
                    if (isReaction) ApplyScaffoldAlignmentToReaction(indigo, obj, options.AlignScaffold);
                    else ApplyScaffoldAlignment(indigo, obj, options.AlignScaffold);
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

    private static IndigoObject ReloadWithCipDescriptors(Indigo indigo, IndigoObject obj, bool isReaction, out string? cipKetJson)
    {
        cipKetJson = null;
        try
        {
            if (isReaction)
            {
                foreach (IndigoObject comp in obj.iterateMolecules())
                {
                    using (comp)
                    {
                        try { comp.addCIPStereoDescriptors(); } catch { }
                    }
                }
            }
            else
            {
                obj.addCIPStereoDescriptors();
            }

            cipKetJson = obj.json();
            if (string.IsNullOrWhiteSpace(cipKetJson))
                return obj;

            var reloaded = isReaction
                ? indigo.loadReaction(cipKetJson)
                : indigo.loadMolecule(cipKetJson);
            if (reloaded != null)
            {
                try { obj.Dispose(); } catch { }
                return reloaded;
            }
        }
        catch { }

        return obj;
    }

    private static void ApplyBondEzLabels(IndigoObject obj, bool isReaction, string cipKetJson)
    {
        if (string.IsNullOrWhiteSpace(cipKetJson) ||
            cipKetJson.IndexOf("\"cip\"", StringComparison.Ordinal) < 0)
            return;

        try
        {
            var serializer = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
            if (serializer.DeserializeObject(cipKetJson) is not Dictionary<string, object> root)
                return;

            var molNodes = ExtractKetMoleculeNodes(root);
            if (molNodes.Count == 0) return;

            if (!isReaction)
            {
                ApplyBondEzLabelsToMolecule(obj, molNodes[0]);
                return;
            }

            int compIdx = 0;
            foreach (IndigoObject comp in obj.iterateMolecules())
            {
                using (comp)
                {
                    if (compIdx < molNodes.Count)
                        ApplyBondEzLabelsToMolecule(comp, molNodes[compIdx]);
                    compIdx++;
                }
            }
        }
        catch { }
    }

    private static List<Dictionary<string, object>> ExtractKetMoleculeNodes(Dictionary<string, object> root)
    {
        var list = new List<Dictionary<string, object>>();
        if (root.TryGetValue("root", out var rootObj) &&
            rootObj is Dictionary<string, object> rootDict &&
            rootDict.TryGetValue("nodes", out var nodesObj) &&
            nodesObj is object[] nodesArr)
        {
            foreach (var n in nodesArr)
            {
                if (n is Dictionary<string, object> nDict &&
                    nDict.TryGetValue("$ref", out var refObj) &&
                    refObj is string refKey &&
                    root.TryGetValue(refKey, out var targetObj) &&
                    targetObj is Dictionary<string, object> targetDict &&
                    targetDict.TryGetValue("type", out var typeObj) &&
                    string.Equals(typeObj as string, "molecule", StringComparison.OrdinalIgnoreCase))
                {
                    list.Add(targetDict);
                }
            }
        }

        if (list.Count == 0)
        {
            foreach (var kv in root)
            {
                if (kv.Value is Dictionary<string, object> dict &&
                    dict.TryGetValue("type", out var typeObj) &&
                    string.Equals(typeObj as string, "molecule", StringComparison.OrdinalIgnoreCase))
                {
                    list.Add(dict);
                }
            }
        }

        return list;
    }

    private static void ApplyBondEzLabelsToMolecule(IndigoObject mol, Dictionary<string, object> molNode)
    {
        if (!molNode.TryGetValue("bonds", out var bondsObj) || bondsObj is not object[] bondsArr)
            return;

        // Snapshot all atom positions once for fast crowding avoidance.
        var atomPositions = new Dictionary<int, (double X, double Y)>();
        foreach (IndigoObject a in mol.iterateAtoms())
        {
            using (a)
            {
                var p = a.xyz();
                atomPositions[a.index()] = (p[0], p[1]);
            }
        }

        for (int bondIdx = 0; bondIdx < bondsArr.Length; bondIdx++)
        {
            if (bondsArr[bondIdx] is not Dictionary<string, object> bondDict) continue;
            if (!bondDict.TryGetValue("cip", out var cipObj) || cipObj is not string cip) continue;
            if (cip != "E" && cip != "Z") continue;
            if (!bondDict.TryGetValue("atoms", out var atomsObj) || atomsObj is not object[] atomPair || atomPair.Length < 2) continue;

            int a0Idx = Convert.ToInt32(atomPair[0], CultureInfo.InvariantCulture);
            int a1Idx = Convert.ToInt32(atomPair[1], CultureInfo.InvariantCulture);
            if (!atomPositions.TryGetValue(a0Idx, out var p0) || !atomPositions.TryGetValue(a1Idx, out var p1))
                continue;

            double mx = (p0.X + p1.X) * 0.5;
            double my = (p0.Y + p1.Y) * 0.5;
            double dx = p1.X - p0.X;
            double dy = p1.Y - p0.Y;
            double len = Math.Sqrt(dx * dx + dy * dy);
            if (len < 1e-6) continue;

            double nx = -dy / len;
            double ny = dx / len;
            double scorePos = 0.0;
            double scoreNeg = 0.0;

            foreach (var kv in atomPositions)
            {
                if (kv.Key == a0Idx || kv.Key == a1Idx) continue;
                double dPos = Math.Sqrt(Math.Pow(kv.Value.X - (mx + nx * 0.6), 2) + Math.Pow(kv.Value.Y - (my + ny * 0.6), 2));
                double dNeg = Math.Sqrt(Math.Pow(kv.Value.X - (mx - nx * 0.6), 2) + Math.Pow(kv.Value.Y - (my - ny * 0.6), 2));
                scorePos += 1.0 / (dPos + 0.25);
                scoreNeg += 1.0 / (dNeg + 0.25);
            }

            // On symmetric ties (e.g. 2-butene), bias to -normal so the label clears the upper parallel double-bond line.
            double sign = scorePos < scoreNeg - 0.05 ? 1.0 : -1.0;
            float tx = (float)(mx + sign * nx * 0.58);
            float ty = (float)(my + sign * ny * 0.58);

            try
            {
                using var sg = mol.addDataSGroup(new[] { a0Idx, a1Idx }, new[] { bondIdx }, "s2i_ez", $"({cip})");
                sg.setDataSGroupXY(tx, ty, "absolute");
            }
            catch { }
        }
    }

    private static void ApplyDarkPastelColorsToReaction(IndigoObject rxn, Dictionary<int, HashSet<int>>? highlightedByComp)
    {
        int compIdx = 0;
        foreach (IndigoObject comp in rxn.iterateMolecules())
        {
            using (comp)
            {
                HashSet<int>? hl = null;
                highlightedByComp?.TryGetValue(compIdx, out hl);
                ApplyDarkPastelColors(comp, hl);
                compIdx++;
            }
        }
    }

    private static void ApplyDarkPastelColors(IndigoObject mol, HashSet<int>? highlightedAtoms)
    {
        try
        {
            foreach (IndigoObject a in mol.iterateAtoms())
            {
                using (a)
                {
                    int idx = a.index();
                    if (highlightedAtoms != null && highlightedAtoms.Contains(idx))
                        continue;

                    var rgb = GetDarkPastelRgbForElement(a.symbol());
                    if (rgb == null) continue;

                    using var sg = mol.addDataSGroup(new[] { idx }, Array.Empty<int>(), DarkAtomColorProperty, rgb);
                    sg.setSGroupDisplay("detached");
                }
            }
        }
        catch { }
    }

    private static string? GetDarkPastelRgbForElement(string? symbol) => symbol switch
    {
        null or "" or "C" or "H" => null, // Pure white base color
        "N" => "0.38,0.65,0.98",          // Sky blue (#60A5FA)
        "O" => "0.97,0.44,0.44",          // Coral red (#F87171)
        "S" => "0.98,0.80,0.08",          // Gold yellow (#FACC15)
        "F" or "Cl" => "0.29,0.87,0.50",  // Mint green (#4ADE80)
        "Br" => "0.98,0.57,0.24",         // Amber orange (#FB923C)
        "I" => "0.75,0.52,0.99",          // Lavender violet (#C084FC)
        "P" => "0.96,0.62,0.04",          // Warm orange (#F59E0B)
        "B" => "0.99,0.73,0.45",          // Soft peach (#FDBA74)
        _ => "0.18,0.83,0.75"             // Teal cyan (#2DD4BF) for Si, metals, etc.
    };

    internal static int CountReactionAtoms(IndigoObject rxn)
    {
        int total = 0;
        foreach (IndigoObject component in rxn.iterateMolecules())
        {
            using (component)
                total += component.countAtoms();
        }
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

    private static Dictionary<int, HashSet<int>> ApplySubstructureHighlightToReaction(IndigoSession session, IndigoObject rxn, RenderOptions options)
    {
        var result = new Dictionary<int, HashSet<int>>();
        if (options.HighlightQueries.Count == 0) return result;
        int compIdx = 0;
        int atomIndexOffset = 0;
        foreach (IndigoObject component in rxn.iterateMolecules())
        {
            using (component)
            {
                int compAtoms = 0;
                try { compAtoms = component.countAtoms(); } catch { }
                var hl = ApplySubstructureHighlight(session, component, options, atomIndexOffset);
                if (hl.Count > 0)
                    result[compIdx] = hl;
                atomIndexOffset += compAtoms;
                compIdx++;
            }
        }
        return result;
    }

    private static HashSet<int> ApplySubstructureHighlight(IndigoSession session, IndigoObject molecule, RenderOptions options, int atomIndexOffset = 0)
    {
        var highlightedAtoms = new HashSet<int>();
        if (options.HighlightQueries.Count == 0) return highlightedAtoms;
        var indigo = session.Indigo;
        try
        {
            indigo.setOption("aromaticity-model", "generic");
            indigo.setOption("render-highlight-color-enabled", true);
            if (!string.IsNullOrWhiteSpace(options.HighlightColor) &&
                ColorHelper.TryGetRgb(options.HighlightColor, out var hr, out var hg, out var hb))
            {
                indigo.setOption("render-highlight-color", (float)hr, (float)hg, (float)hb);
            }
            else
            {
                indigo.setOption("render-highlight-color", 0.92f, 0.18f, 0.18f);
            }
            indigo.setOption("render-highlight-thickness-enabled", true);

            HashSet<int>? globalExactIndices = null;
            List<string>? smartsQueries = null;
            foreach (var rawQuery in options.HighlightQueries)
            {
                if (string.IsNullOrWhiteSpace(rawQuery)) continue;
                var trimmed = rawQuery.Trim();
                if (RenderOptions.IsAtomIndexToken(trimmed))
                {
                    if (!RenderOptions.TryParseAtomIndexToken(trimmed, out var parsedIndices, out var atomErr))
                    {
                        var msg = atomErr ?? $"Invalid atom highlight selector: '{rawQuery}'";
                        DiagnosticLog.Warn("Highlight", msg);
                        throw new InvalidSmilesException(msg);
                    }
                    globalExactIndices ??= new HashSet<int>();
                    foreach (var idx in parsedIndices)
                        globalExactIndices.Add(idx);
                }
                else
                {
                    smartsQueries ??= new List<string>();
                    smartsQueries.Add(trimmed);
                }
            }

            // 1. Exact 1-based atom selection (@1-6,12) -> highlights ONLY selected atoms and bonds connecting them.
            if (globalExactIndices != null && globalExactIndices.Count > 0)
            {
                int atomCount = 0;
                try { atomCount = molecule.countAtoms(); } catch { }
                var localExactAtoms = new HashSet<int>();
                foreach (var globalIdx in globalExactIndices)
                {
                    int localIdx = globalIdx - atomIndexOffset;
                    if (localIdx < 0 || localIdx >= atomCount) continue;
                    try
                    {
                        using var origAtom = molecule.getAtom(localIdx);
                        if (origAtom != null)
                        {
                            origAtom.highlight();
                            localExactAtoms.Add(localIdx);
                            highlightedAtoms.Add(localIdx);
                        }
                    }
                    catch { }
                }

                if (localExactAtoms.Count >= 2)
                {
                    foreach (IndigoObject bond in molecule.iterateBonds())
                    {
                        using (bond)
                        {
                            try
                            {
                                using var s = bond.source();
                                using var d = bond.destination();
                                if (localExactAtoms.Contains(s.index()) && localExactAtoms.Contains(d.index()))
                                    bond.highlight();
                            }
                            catch { }
                        }
                    }
                }
            }

            // 2. SMARTS / SMILES substructure pattern queries -> highlights all matching occurrences.
            if (smartsQueries != null && smartsQueries.Count > 0)
            {
                // Match on a cloned molecule so aromatization never disturbs Kekulé bonds or CIP flags on the rendered object.
                using var matchTarget = molecule.clone();
                try { matchTarget.dearomatize(); } catch { }
                try { matchTarget.aromatize(); } catch { }

                using var matcher = indigo.substructureMatcher(matchTarget);
                foreach (var queryStr in smartsQueries)
                {
                    var queryObj = session.GetOrLoadCachedQuery(queryStr);
                    if (queryObj == null)
                    {
                        var msg = $"Invalid highlight SMARTS/SMILES query: '{queryStr}'";
                        DiagnosticLog.Warn("Highlight", msg);
                        throw new InvalidSmilesException(msg);
                    }

                    foreach (IndigoObject m in matcher.iterateMatches(queryObj))
                    {
                        using (m)
                        {
                            foreach (IndigoObject qa in queryObj.iterateAtoms())
                            {
                                using (qa)
                                {
                                    try
                                    {
                                        using var mappedAtom = m.mapAtom(qa);
                                        if (mappedAtom != null)
                                        {
                                            int idx = mappedAtom.index();
                                            using var origAtom = molecule.getAtom(idx);
                                            origAtom?.highlight();
                                            highlightedAtoms.Add(idx);
                                        }
                                    }
                                    catch { }
                                }
                            }
                            foreach (IndigoObject qb in queryObj.iterateBonds())
                            {
                                using (qb)
                                {
                                    try
                                    {
                                        using var mappedBond = m.mapBond(qb);
                                        if (mappedBond != null)
                                        {
                                            using var origBond = molecule.getBond(mappedBond.index());
                                            origBond?.highlight();
                                        }
                                    }
                                    catch { }
                                }
                            }
                        }
                    }
                }
            }
        }
        catch (InvalidSmilesException) { throw; }
        catch { }
        return highlightedAtoms;
    }

    private static void ApplyScaffoldAlignmentToReaction(Indigo indigo, IndigoObject rxn, string? alignScaffold)
    {
        if (string.IsNullOrWhiteSpace(alignScaffold)) return;
        foreach (IndigoObject component in rxn.iterateMolecules())
        {
            using (component)
                ApplyScaffoldAlignment(indigo, component, alignScaffold);
        }
    }

    private static IndigoObject? TryLoadScaffoldWithLayout(Indigo indigo, string scaffoldText)
    {
        // Try standard SMILES first so layout() computes clean canonical 2D coordinates,
        // then transfer those coordinates onto a query molecule for substructure matching.
        try
        {
            using var mol = indigo.loadMolecule(scaffoldText);
            if (mol != null && mol.countAtoms() >= 2)
            {
                mol.dearomatize();
                mol.layout();
                var molfile = mol.molfile();
                var queryFromMol = indigo.loadQueryMolecule(molfile);
                if (queryFromMol != null)
                {
                    try { queryFromMol.aromatize(); } catch { }
                    return queryFromMol;
                }
            }
        }
        catch { }

        // Fallback: SMARTS / query molecule directly
        try
        {
            var q = TryLoadQueryForMatching(indigo, scaffoldText);
            if (q != null && q.countAtoms() >= 2)
            {
                q.layout();
                return q;
            }
            q?.Dispose();
        }
        catch { }

        return null;
    }

    /// <summary>
    /// Aligns the 2D coordinates of a molecule onto a reference scaffold using Indigo's native
    /// rigid-body alignAtoms (2D translation + proper rotation only; preserves R/S stereochemistry).
    /// Silently no-ops if the molecule does not contain the scaffold.
    /// </summary>
    internal static void ApplyScaffoldAlignment(Indigo indigo, IndigoObject molecule, string? alignScaffold)
    {
        if (string.IsNullOrWhiteSpace(alignScaffold)) return;
        try
        {
            using var scaffold = TryLoadScaffoldWithLayout(indigo, alignScaffold!.Trim());
            if (scaffold == null)
            {
                var msg = $"Invalid align scaffold SMILES/SMARTS (requires >=2 atoms): '{alignScaffold}'";
                DiagnosticLog.Warn("Align", msg);
                throw new InvalidSmilesException(msg);
            }

            using var targetForMatch = molecule.clone();
            try { targetForMatch.dearomatize(); } catch { }
            try { targetForMatch.aromatize(); } catch { }

            using var matcher = indigo.substructureMatcher(targetForMatch);
            using var match = matcher.match(scaffold);
            if (match == null) return;

            var atomIds = new List<int>();
            var desiredXyz = new List<float>();
            foreach (IndigoObject qa in scaffold.iterateAtoms())
            {
                using (qa)
                {
                    using var mapped = match.mapAtom(qa);
                    if (mapped == null) continue;
                    var xyz = qa.xyz();
                    atomIds.Add(mapped.index());
                    desiredXyz.Add(xyz[0]);
                    desiredXyz.Add(xyz[1]);
                    desiredXyz.Add(xyz[2]);
                }
            }

            if (atomIds.Count >= 2)
            {
                molecule.alignAtoms(atomIds.ToArray(), desiredXyz.ToArray());
            }
        }
        catch (InvalidSmilesException) { throw; }
        catch { }
    }

    private static void ApplyTransformToReaction(IndigoObject rxn, string? transform)
    {
        if (string.IsNullOrWhiteSpace(transform)) return;
        foreach (IndigoObject component in rxn.iterateMolecules())
        {
            using (component)
                ApplyTransform(component, transform);
        }
    }

    internal static void ApplyTransform(IndigoObject molecule, string? transform)
    {
        if (string.IsNullOrWhiteSpace(transform)) return;

        // Combine all planar clockwise rotations into a single pass (det = +1, preserves R/S stereochemistry).
        double totalDegrees = 0.0;
        var tokens = transform!.ToLowerInvariant().Split(TransformSeparators, StringSplitOptions.RemoveEmptyEntries);
        foreach (var token in tokens)
        {
            if (token == "rot90") totalDegrees += 90.0;
            else if (token == "rot180") totalDegrees += 180.0;
            else if (token == "rot270") totalDegrees += 270.0;
            else if (token.StartsWith("rot", StringComparison.Ordinal) &&
                     double.TryParse(token.Substring(3), NumberStyles.Float, CultureInfo.InvariantCulture, out var deg) &&
                     !double.IsNaN(deg) && !double.IsInfinity(deg))
            {
                totalDegrees += deg;
            }
        }

        double normDeg = ((totalDegrees % 360.0) + 360.0) % 360.0;
        if (normDeg < 1e-6 || Math.Abs(normDeg - 360.0) < 1e-6) return;

        // Exact integer quarter-turn fast paths avoid floating-point drift.
        int exactQuarter = Math.Abs(normDeg - 90.0) < 1e-6 ? 1
            : Math.Abs(normDeg - 180.0) < 1e-6 ? 2
            : Math.Abs(normDeg - 270.0) < 1e-6 ? 3
            : 0;

        if (exactQuarter > 0)
        {
            foreach (IndigoObject a in molecule.iterateAtoms())
            {
                using (a)
                {
                    var p = a.xyz();
                    switch (exactQuarter)
                    {
                        case 1: a.setXYZ(p[1], -p[0], p[2]); break;
                        case 2: a.setXYZ(-p[0], -p[1], p[2]); break;
                        case 3: a.setXYZ(-p[1], p[0], p[2]); break;
                    }
                }
            }
            return;
        }

        double rad = normDeg * (Math.PI / 180.0);
        double cos = Math.Cos(rad);
        double sin = Math.Sin(rad);
        foreach (IndigoObject a in molecule.iterateAtoms())
        {
            using (a)
            {
                var p = a.xyz();
                float nx = (float)(p[0] * cos + p[1] * sin);
                float ny = (float)(-p[0] * sin + p[1] * cos);
                a.setXYZ(nx, ny, p[2]);
            }
        }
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
