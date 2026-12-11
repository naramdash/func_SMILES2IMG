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
        indigo.setOption("render-bond-length", options.BondLength ?? 80.0);
        indigo.setOption("render-margins", 30, 30);
        indigo.setOption("render-relative-thickness", options.RelativeThickness ?? 1.5);
        indigo.setOption("aromaticity-model", "generic");
        indigo.setOption("render-coloring", options.Color);
        indigo.setOption("render-atom-ids-visible", options.AtomNumbers ? "true" : "false");
        indigo.setOption("render-atom-bond-ids-from-one", "true");
        indigo.setOption("render-stereo-style", options.StereoLabels ? "ext" : "none");
        indigo.setOption("render-highlight-color-enabled", false);
        indigo.setOption("render-highlight-color", 0.92f, 0.18f, 0.18f);
        indigo.setOption("render-highlight-thickness-enabled", false);
        indigo.setOption("render-label-mode", options.AllCarbons ? "all" : "hetero");

        if (enableLayoutOptions)
        {
            indigo.setOption("smart-layout", "true");
            indigo.setOption("layout-orientation", "horizontal");
        }

        ApplyBackground(indigo, options.Background);
        ApplyBaseColor(indigo, options.BaseColor);
    }

    private static byte[] RenderCore(string smiles, RenderOptions options, string outputFormat)
    {
        options ??= new RenderOptions();
        var session = GetSession();
        var indigo = session.Indigo;
        var renderer = session.Renderer;

        ConfigureRendererOptions(indigo, options, outputFormat, enableLayoutOptions: true);

        var normalized = Normalize(smiles);
        if (IsReactionSmiles(normalized))
        {
            using var rxn = ParseReaction(indigo, normalized, out var totalAtoms);

            if (options.HighlightQueries.Count > 0)
                ApplySubstructureHighlightToReaction(session, rxn, options);

            if (options.UnfoldHydrogens)
            {
                try { rxn.unfoldHydrogens(); } catch { }
            }

            if (options.AllCarbons)
                indigo.setOption("render-label-mode", "all");
            else if (totalAtoms <= 4)
                indigo.setOption("render-label-mode", "terminal-hetero");
            else
                indigo.setOption("render-label-mode", "hetero");

            rxn.dearomatize();
            rxn.layout();
            if (!string.IsNullOrWhiteSpace(options.AlignScaffold))
                ApplyScaffoldAlignmentToReaction(indigo, rxn, options.AlignScaffold);
            if (!string.IsNullOrWhiteSpace(options.Transform))
                ApplyTransformToReaction(rxn, options.Transform);

            return renderer.renderToBuffer(rxn);
        }

        using var molecule = Parse(session, normalized);

        if (options.HighlightQueries.Count > 0)
            ApplySubstructureHighlight(session, molecule, options);

        if (options.UnfoldHydrogens)
            molecule.unfoldHydrogens();

        if (options.AllCarbons)
            indigo.setOption("render-label-mode", "all");
        else if (molecule.countAtoms() <= 4)
            indigo.setOption("render-label-mode", "terminal-hetero");
        else
            indigo.setOption("render-label-mode", "hetero");

        molecule.dearomatize();
        molecule.layout();
        if (!string.IsNullOrWhiteSpace(options.AlignScaffold))
            ApplyScaffoldAlignment(indigo, molecule, options.AlignScaffold);
        ApplyTransform(molecule, options.Transform);

        return renderer.renderToBuffer(molecule);
    }

    private static byte[]? RenderKetCore(string ket, RenderOptions? options, string outputFormat)
    {
        if (string.IsNullOrWhiteSpace(ket)) return null;
        var cleanKet = CleanKet(ket);
        options ??= new RenderOptions();
        var session = GetSession();
        var indigo = session.Indigo;
        var renderer = session.Renderer;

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

        using (obj)
        {
            if (options.UnfoldHydrogens)
            {
                try { obj.unfoldHydrogens(); } catch { }
            }

            if (options.HighlightQueries.Count > 0)
            {
                if (isReaction)
                    ApplySubstructureHighlightToReaction(session, obj, options);
                else
                    ApplySubstructureHighlight(session, obj, options);
                try { obj.dearomatize(); } catch { }
            }

            if (!options.AllCarbons)
            {
                try
                {
                    int atomCount = isReaction ? CountReactionAtoms(obj) : obj.countAtoms();
                    indigo.setOption("render-label-mode", atomCount <= 4 ? "terminal-hetero" : "hetero");
                }
                catch { }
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
            catch { }

            return renderer.renderToBuffer(obj);
        }
    }

    private static int CountReactionAtoms(IndigoObject rxn)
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
    {
        pngBytes = null;
        ket = null;
        smiles = null;

        var input = StripStructurePrefixes(rawInput, out var embeddedSmiles);
        if (string.IsNullOrWhiteSpace(input)) return false;

        options ??= RenderOptions.Default;

        // 0. Check if input is ChemDraw XML (CDXML)
        if (IsCdxml(input))
        {
            if (TryConvertCdxmlToKetAndSmiles(input, out var cdxmlKet, out var cdxmlSmiles))
            {
                if (!string.IsNullOrWhiteSpace(cdxmlKet))
                {
                    try
                    {
                        pngBytes = RenderKet(cdxmlKet!, options);
                        if (pngBytes != null && pngBytes.Length > 0)
                        {
                            ket = cdxmlKet;
                            smiles = !string.IsNullOrWhiteSpace(embeddedSmiles) ? embeddedSmiles : (cdxmlSmiles ?? "");
                            return true;
                        }
                    }
                    catch { }
                }

                if (!string.IsNullOrWhiteSpace(cdxmlSmiles))
                {
                    try
                    {
                        pngBytes = Render(cdxmlSmiles!, options);
                        if (pngBytes != null && pngBytes.Length > 0)
                        {
                            ket = cdxmlKet;
                            smiles = cdxmlSmiles;
                            return true;
                        }
                    }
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
                pngBytes = RenderKet(input, options);
                if (pngBytes != null && pngBytes.Length > 0)
                {
                    ket = input;
                    smiles = !string.IsNullOrWhiteSpace(embeddedSmiles)
                        ? embeddedSmiles
                        : (TryConvertToSmiles(input) ?? "");
                    return true;
                }
            }
            catch { }
        }

        // 2. Try standard SMILES / InChI / Reaction SMILES rendering
        try
        {
            pngBytes = Render(input, options);
            if (pngBytes != null && pngBytes.Length > 0)
            {
                smiles = IsInchi(input) ? (TryConvertToSmiles(input) ?? NormalizeInchi(input)) : Normalize(input);
                return true;
            }
        }
        catch { }

        // 3. Fallback for Molfile / non-standard canvases via RenderKet
        try
        {
            pngBytes = RenderKet(input, options);
            if (pngBytes != null && pngBytes.Length > 0)
            {
                smiles = TryConvertToSmiles(input) ?? input;
                return true;
            }
        }
        catch { }

        return false;
    }

    private static void ApplySubstructureHighlightToReaction(IndigoSession session, IndigoObject rxn, RenderOptions options)
    {
        if (options.HighlightQueries.Count == 0) return;
        foreach (IndigoObject component in rxn.iterateMolecules())
        {
            using (component)
                ApplySubstructureHighlight(session, component, options);
        }
    }

    private static void ApplySubstructureHighlight(IndigoSession session, IndigoObject molecule, RenderOptions options)
    {
        if (options.HighlightQueries.Count == 0) return;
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

            try { molecule.dearomatize(); } catch { }
            try { molecule.aromatize(); } catch { }

            using var matcher = indigo.substructureMatcher(molecule);
            foreach (var rawQuery in options.HighlightQueries)
            {
                if (string.IsNullOrWhiteSpace(rawQuery)) continue;
                var queryObj = session.GetOrLoadCachedQuery(rawQuery.Trim());
                if (queryObj == null)
                {
                    var msg = $"Invalid highlight SMARTS/SMILES query: '{rawQuery}'";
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
                                    mappedAtom?.highlight();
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
                                    mappedBond?.highlight();
                                }
                                catch { }
                            }
                        }
                    }
                }
            }
        }
        catch (InvalidSmilesException) { throw; }
        catch { }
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

    private static void ApplyBaseColor(Indigo indigo, string? baseColor)
    {
        if (!string.IsNullOrWhiteSpace(baseColor) && ColorHelper.TryGetRgb(baseColor, out var r, out var g, out var b))
            indigo.setOption("render-base-color", r, g, b);
        else
            indigo.setOption("render-base-color", 0.0, 0.0, 0.0); // default black ink (prevents thread-local leak)
    }
}
