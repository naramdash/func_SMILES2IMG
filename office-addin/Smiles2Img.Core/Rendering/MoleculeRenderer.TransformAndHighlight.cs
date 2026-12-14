using System;
using System.Collections.Generic;
using System.Globalization;
using com.epam.indigo;

namespace Smiles2Img.Rendering;

public static partial class MoleculeRenderer
{
    private static readonly char[] TransformSeparators = [' ', ',', '|', ';'];

    private static Dictionary<int, HashSet<int>> ApplySubstructureHighlightToReaction(IndigoSession session, IndigoObject rxn, RenderOptions options)
    {
        var result = new Dictionary<int, HashSet<int>>();
        if (options.HighlightQueries.Count == 0) return result;
        int compIdx = 0;
        int atomIndexOffset = 0;
        IndigoIter.ForEach(rxn.iterateMolecules(), component =>
        {
            int compAtoms = 0;
            try { compAtoms = component.countAtoms(); } catch { }
            var hl = ApplySubstructureHighlight(session, component, options, atomIndexOffset);
            if (hl.Count > 0)
                result[compIdx] = hl;
            atomIndexOffset += compAtoms;
            compIdx++;
        });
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
                    IndigoIter.ForEach(molecule.iterateBonds(), bond =>
                    {
                        try
                        {
                            using var s = bond.source();
                            using var d = bond.destination();
                            if (localExactAtoms.Contains(s.index()) && localExactAtoms.Contains(d.index()))
                                bond.highlight();
                        }
                        catch { }
                    });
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

                    IndigoIter.ForEach(matcher.iterateMatches(queryObj), m =>
                    {
                        IndigoIter.ForEach(queryObj.iterateAtoms(), qa =>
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
                        });
                        IndigoIter.ForEach(queryObj.iterateBonds(), qb =>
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
                        });
                    });
                }
            }
        }
        catch (InvalidSmilesException) { throw; }
        catch { }
        return highlightedAtoms;
    }

    private static void ApplyScaffoldAlignmentToReaction(IndigoSession session, IndigoObject rxn, string? alignScaffold)
    {
        if (string.IsNullOrWhiteSpace(alignScaffold)) return;
        IndigoIter.ForEach(rxn.iterateMolecules(), component => ApplyScaffoldAlignment(session, component, alignScaffold));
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
        IndigoObject? q = null;
        try
        {
            q = TryLoadQueryForMatching(indigo, scaffoldText);
            if (q != null && q.countAtoms() >= 2)
            {
                q.layout();
                var ready = q;
                q = null;
                return ready;
            }
        }
        catch { }
        finally
        {
            try { q?.Dispose(); } catch { }
        }

        return null;
    }

    /// <summary>
    /// Aligns the 2D coordinates of a molecule onto a reference scaffold using Indigo's native
    /// rigid-body alignAtoms (2D translation + proper rotation only; preserves R/S stereochemistry).
    /// Silently no-ops if the molecule does not contain the scaffold.
    /// </summary>
    internal static void ApplyScaffoldAlignment(IndigoSession session, IndigoObject molecule, string? alignScaffold)
    {
        if (string.IsNullOrWhiteSpace(alignScaffold)) return;
        try
        {
            var scaffold = session.GetOrLoadCachedScaffold(alignScaffold!.Trim());
            if (scaffold == null)
            {
                var msg = $"Invalid align scaffold SMILES/SMARTS (requires >=2 atoms): '{alignScaffold}'";
                DiagnosticLog.Warn("Align", msg);
                throw new InvalidSmilesException(msg);
            }

            AlignMoleculeToScaffold(session.Indigo, molecule, scaffold);
        }
        catch (InvalidSmilesException) { throw; }
        catch { }
    }

    private static void AlignMoleculeToScaffold(Indigo indigo, IndigoObject molecule, IndigoObject scaffold)
    {
        using var targetForMatch = molecule.clone();
        try { targetForMatch.dearomatize(); } catch { }
        try { targetForMatch.aromatize(); } catch { }

        using var matcher = indigo.substructureMatcher(targetForMatch);
        using var match = matcher.match(scaffold);
        if (match == null) return;

        var atomIds = new List<int>();
        var desiredXyz = new List<float>();
        IndigoIter.ForEach(scaffold.iterateAtoms(), qa =>
        {
            using var mapped = match.mapAtom(qa);
            if (mapped == null) return;
            var xyz = qa.xyz();
            atomIds.Add(mapped.index());
            desiredXyz.Add(xyz[0]);
            desiredXyz.Add(xyz[1]);
            desiredXyz.Add(xyz[2]);
        });

        if (atomIds.Count >= 2)
        {
            molecule.alignAtoms(atomIds.ToArray(), desiredXyz.ToArray());
        }
    }

    private static void ApplyTransformToReaction(IndigoObject rxn, string? transform)
    {
        if (string.IsNullOrWhiteSpace(transform)) return;
        IndigoIter.ForEach(rxn.iterateMolecules(), component => ApplyTransform(component, transform));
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
            IndigoIter.ForEach(molecule.iterateAtoms(), a =>
            {
                var p = a.xyz();
                switch (exactQuarter)
                {
                    case 1: a.setXYZ(p[1], -p[0], p[2]); break;
                    case 2: a.setXYZ(-p[0], -p[1], p[2]); break;
                    case 3: a.setXYZ(-p[1], p[0], p[2]); break;
                }
            });
            return;
        }

        double rad = normDeg * (Math.PI / 180.0);
        double cos = Math.Cos(rad);
        double sin = Math.Sin(rad);
        IndigoIter.ForEach(molecule.iterateAtoms(), a =>
        {
            var p = a.xyz();
            float nx = (float)(p[0] * cos + p[1] * sin);
            float ny = (float)(-p[0] * sin + p[1] * cos);
            a.setXYZ(nx, ny, p[2]);
        });
    }
}
