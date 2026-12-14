using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using com.epam.indigo;

namespace Smiles2Img.Rendering;

/// <summary>
/// Atom metadata and pixel-exact 2D image coordinates captured from a rendered single-molecule Indigo preview.
/// </summary>
public sealed class PreviewAtomInfo
{
    public int Index { get; internal set; }
    public string Symbol { get; internal set; } = "";
    public int AtomicNumber { get; internal set; }
    public float ImageX { get; internal set; }
    public float ImageY { get; internal set; }
    public bool IsHighlighted { get; internal set; }
    public bool IsAromatic { get; internal set; }
    public int TotalHydrogens { get; internal set; }
    public int HeavyDegree { get; internal set; }
    public int FormalCharge { get; internal set; }
    public int[] RingIds { get; internal set; } = Array.Empty<int>();
}

/// <summary>
/// Bond connectivity and order metadata captured alongside <see cref="PreviewAtomInfo"/> for graph traversal
/// and guaranteed-valid SMARTS fallback construction.
/// </summary>
public sealed class PreviewBondInfo
{
    public int AtomA { get; internal set; }
    public int AtomB { get; internal set; }
    public int Order { get; internal set; } // 1 = single, 2 = double, 3 = triple, 4 = aromatic
    public bool IsAromatic { get; internal set; }
}

/// <summary>
/// Interactive atom/bond coordinate map for a single-molecule 2D preview image.
/// Supports pixel-exact mouse hit-testing, marquee box selection, double-click ring selection,
/// and deterministic SMILES/SMARTS substructure query extraction for <c>StyleEditorDialog</c>.
/// </summary>
public sealed class InteractivePreviewMap
{
    private static readonly Regex SvgSizeRegex = new(
        @"width=""([0-9.]+)""\s+height=""([0-9.]+)""",
        RegexOptions.Compiled | RegexOptions.CultureInvariant);

    private static readonly Regex SvgMatrixRegex = new(
        @"transform=""matrix\(\s*([0-9eE.+\-]+)\s*,\s*0\s*,\s*0\s*,\s*([0-9eE.+\-]+)\s*,\s*([0-9eE.+\-]+)\s*,\s*([0-9eE.+\-]+)\s*\)""",
        RegexOptions.Compiled | RegexOptions.CultureInvariant);

    private readonly string _extractionMolOrSmiles;
    private readonly Dictionary<int, PreviewAtomInfo> _atomByIndex;
    private readonly Dictionary<int, List<(int Neighbor, PreviewBondInfo Bond)>> _adjacency;

    public int ImageWidth { get; }
    public int ImageHeight { get; }
    public IReadOnlyList<PreviewAtomInfo> Atoms { get; }
    public IReadOnlyList<PreviewBondInfo> Bonds { get; }
    public IReadOnlyList<int[]> Rings { get; }
    public HashSet<int> HighlightedAtoms { get; }

    private InteractivePreviewMap(
        int imageWidth,
        int imageHeight,
        string extractionMolOrSmiles,
        List<PreviewAtomInfo> atoms,
        List<PreviewBondInfo> bonds,
        List<int[]> rings,
        HashSet<int> highlightedAtoms)
    {
        ImageWidth = imageWidth;
        ImageHeight = imageHeight;
        _extractionMolOrSmiles = extractionMolOrSmiles;
        Atoms = atoms;
        Bonds = bonds;
        Rings = rings;
        HighlightedAtoms = highlightedAtoms;

        _atomByIndex = new Dictionary<int, PreviewAtomInfo>(atoms.Count);
        _adjacency = new Dictionary<int, List<(int, PreviewBondInfo)>>(atoms.Count);
        foreach (var a in atoms)
        {
            _atomByIndex[a.Index] = a;
            _adjacency[a.Index] = new List<(int, PreviewBondInfo)>();
        }
        foreach (var b in bonds)
        {
            if (_adjacency.TryGetValue(b.AtomA, out var la) && _adjacency.TryGetValue(b.AtomB, out var lb))
            {
                la.Add((b.AtomB, b));
                lb.Add((b.AtomA, b));
            }
        }
    }

    internal static InteractivePreviewMap? CaptureFromRenderedObject(
        MoleculeRenderer.IndigoSession session,
        IndigoObject obj,
        HashSet<int>? highlightedAtoms,
        RenderOptions options,
        byte[] pngBytes)
    {
        if (pngBytes == null || pngBytes.Length == 0)
            return null;

        int pngW, pngH;
        try
        {
            using var ms = new MemoryStream(pngBytes);
            using var img = Image.FromStream(ms, useEmbeddedColorManagement: false, validateImageData: false);
            pngW = img.Width;
            pngH = img.Height;
        }
        catch
        {
            return null;
        }
        if (pngW <= 0 || pngH <= 0) return null;

        // Capture SVG transform matrix from the exact same post-layout/post-transform Indigo object
        double svgW = pngW, svgH = pngH;
        double matScale = 0, matTx = 0, matTy = 0;
        bool hasSvgMatrix = false;
        try
        {
            session.Indigo.setOption("render-output-format", "svg");
            var svgBytes = session.Renderer.renderToBuffer(obj);
            if (svgBytes != null && svgBytes.Length > 0)
            {
                var svgText = Encoding.UTF8.GetString(svgBytes);
                var sm = SvgSizeRegex.Match(svgText);
                if (sm.Success &&
                    double.TryParse(sm.Groups[1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var parsedW) &&
                    double.TryParse(sm.Groups[2].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var parsedH) &&
                    parsedW > 0 && parsedH > 0)
                {
                    svgW = parsedW;
                    svgH = parsedH;
                }

                var mm = SvgMatrixRegex.Match(svgText);
                if (mm.Success &&
                    double.TryParse(mm.Groups[1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var parsedScale) &&
                    double.TryParse(mm.Groups[3].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var parsedTx) &&
                    double.TryParse(mm.Groups[4].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var parsedTy) &&
                    parsedScale > 0)
                {
                    matScale = parsedScale;
                    matTx = parsedTx;
                    matTy = parsedTy;
                    hasSvgMatrix = true;
                }
            }
        }
        catch { }
        finally
        {
            try { session.Indigo.setOption("render-output-format", "png"); } catch { }
        }

        // Snapshot exact topology + coordinates from a cloned copy so aromatization for ring/bond classification
        // never perturbs the rendered Indigo object.
        try
        {
            using var clone = obj.clone();
            var rawCoords = new Dictionary<int, (double X, double Y, string Symbol, int AtomicNum, int ImplicitH, int Charge)>();
            double minX = double.MaxValue, maxX = double.MinValue;
            double minY = double.MaxValue, maxY = double.MinValue;

            bool hasHeavyAtom = false;
            foreach (IndigoObject a in clone.iterateAtoms())
            {
                using (a)
                {
                    int idx = a.index();
                    int z = 0;
                    try { z = a.atomicNumber(); } catch { }
                    if (z > 1) hasHeavyAtom = true;
                    string sym = "";
                    try { sym = a.symbol() ?? ""; } catch { }
                    int implicitH = 0;
                    try { implicitH = Math.Max(0, a.countImplicitHydrogens()); } catch { }
                    int charge = 0;
                    try { charge = a.charge() ?? 0; } catch { }
                    var xyz = a.xyz();
                    double x = xyz != null && xyz.Length > 0 ? xyz[0] : 0;
                    double y = xyz != null && xyz.Length > 1 ? xyz[1] : 0;
                    rawCoords[idx] = (x, y, sym, z, implicitH, charge);
                    if (x < minX) minX = x;
                    if (x > maxX) maxX = x;
                    if (y < minY) minY = y;
                    if (y > maxY) maxY = y;
                }
            }

            if (rawCoords.Count == 0)
                return null;

            // Compute average 2D bond length in world coords (Indigo normalizes coordinates by avg bond length)
            double bondLenSum = 0;
            int bondLenCount = 0;
            foreach (IndigoObject b in clone.iterateBonds())
            {
                using (b)
                {
                    using var s = b.source();
                    using var d = b.destination();
                    if (rawCoords.TryGetValue(s.index(), out var p1) && rawCoords.TryGetValue(d.index(), out var p2))
                    {
                        double dx = p2.X - p1.X;
                        double dy = p2.Y - p1.Y;
                        double len = Math.Sqrt(dx * dx + dy * dy);
                        if (len > 1e-4)
                        {
                            bondLenSum += len;
                            bondLenCount++;
                        }
                    }
                }
            }
            double avgBondLen = bondLenCount > 0 ? (bondLenSum / bondLenCount) : 1.0;

            // Serialize clean unhighlighted Kekule molblock BEFORE aromatize() (avoids V2000 bond-type-4
            // and CXSMILES '|ha:...|' highlight extensions) so createSubmolecule().smiles() emits pure 'c1ccccc1'.
            string extractionMol = "";
            try
            {
                clone.unhighlight();
                extractionMol = clone.molfile() ?? "";
            }
            catch { }

            // Aromatize clone to obtain accurate aromaticity flags, bond orders, and SSSR rings
            try { clone.aromatize(); } catch { }

            var aromaticAtoms = new HashSet<int>();
            var explicitHCounts = new Dictionary<int, int>();
            var heavyDegrees = new Dictionary<int, int>();
            var bonds = new List<PreviewBondInfo>();
            foreach (IndigoObject b in clone.iterateBonds())
            {
                using (b)
                {
                    using var s = b.source();
                    using var d = b.destination();
                    int idxA = s.index();
                    int idxB = d.index();
                    bool aIsH = rawCoords.TryGetValue(idxA, out var ca) && ca.AtomicNum == 1;
                    bool bIsH = rawCoords.TryGetValue(idxB, out var cb) && cb.AtomicNum == 1;
                    if (hasHeavyAtom && (aIsH || bIsH))
                    {
                        if (aIsH && !bIsH)
                            explicitHCounts[idxB] = explicitHCounts.TryGetValue(idxB, out var cntB) ? cntB + 1 : 1;
                        else if (bIsH && !aIsH)
                            explicitHCounts[idxA] = explicitHCounts.TryGetValue(idxA, out var cntA) ? cntA + 1 : 1;
                        continue;
                    }

                    heavyDegrees[idxA] = heavyDegrees.TryGetValue(idxA, out var degA) ? degA + 1 : 1;
                    heavyDegrees[idxB] = heavyDegrees.TryGetValue(idxB, out var degB) ? degB + 1 : 1;

                    int order = 1;
                    try { order = b.bondOrder(); } catch { }
                    bool isArom = order == 4;
                    if (isArom)
                    {
                        aromaticAtoms.Add(idxA);
                        aromaticAtoms.Add(idxB);
                    }
                    bonds.Add(new PreviewBondInfo
                    {
                        AtomA = idxA,
                        AtomB = idxB,
                        Order = order,
                        IsAromatic = isArom
                    });
                }
            }

            var rings = new List<int[]>();
            var atomRingMap = new Dictionary<int, List<int>>();
            try
            {
                foreach (IndigoObject ring in clone.iterateSSSR())
                {
                    using (ring)
                    {
                        var rAtoms = new List<int>();
                        foreach (IndigoObject ra in ring.iterateAtoms())
                        {
                            using (ra)
                            {
                                int rIdx = ra.index();
                                if (!hasHeavyAtom || (rawCoords.TryGetValue(rIdx, out var rc) && rc.AtomicNum != 1))
                                    rAtoms.Add(rIdx);
                            }
                        }
                        if (rAtoms.Count >= 3)
                        {
                            int ringId = rings.Count;
                            rings.Add(rAtoms.ToArray());
                            foreach (var rIdx in rAtoms)
                            {
                                if (!atomRingMap.TryGetValue(rIdx, out var list))
                                {
                                    list = new List<int>();
                                    atomRingMap[rIdx] = list;
                                }
                                list.Add(ringId);
                            }
                        }
                    }
                }
            }
            catch { }

            double scaleX = pngW / svgW;
            double scaleY = pngH / svgH;
            double fallbackScale = options.EffectiveBondLength / avgBondLen;
            double worldCenterX = (minX + maxX) * 0.5;
            double worldCenterY = (minY + maxY) * 0.5;

            var hlSet = highlightedAtoms != null ? new HashSet<int>(highlightedAtoms) : new HashSet<int>();
            var filteredHl = new HashSet<int>();
            var atoms = new List<PreviewAtomInfo>(rawCoords.Count);

            foreach (var kv in rawCoords.OrderBy(k => k.Key))
            {
                int idx = kv.Key;
                var info = kv.Value;
                // Hide unfolded explicit hydrogens from interactive click/drag targets on normal organic molecules
                if (hasHeavyAtom && info.AtomicNum == 1)
                    continue;

                float px, py;
                if (hasSvgMatrix && rawCoords.Count > 1)
                {
                    double sx = matTx + matScale * ((info.X - minX) / avgBondLen);
                    double sy = matTy + matScale * ((maxY - info.Y) / avgBondLen);
                    px = (float)(sx * scaleX);
                    py = (float)(sy * scaleY);
                }
                else if (rawCoords.Count == 1)
                {
                    px = pngW * 0.5f;
                    py = pngH * 0.5f;
                }
                else
                {
                    px = (float)(pngW * 0.5 + (info.X - worldCenterX) * fallbackScale);
                    py = (float)(pngH * 0.5 - (info.Y - worldCenterY) * fallbackScale);
                }

                bool isHl = hlSet.Contains(idx);
                if (isHl) filteredHl.Add(idx);

                int totalH = info.ImplicitH + (explicitHCounts.TryGetValue(idx, out var eh) ? eh : 0);
                int heavyDeg = heavyDegrees.TryGetValue(idx, out var hd) ? hd : 0;

                atoms.Add(new PreviewAtomInfo
                {
                    Index = idx,
                    Symbol = info.Symbol,
                    AtomicNumber = info.AtomicNum,
                    ImageX = px,
                    ImageY = py,
                    IsHighlighted = isHl,
                    IsAromatic = aromaticAtoms.Contains(idx),
                    TotalHydrogens = totalH,
                    HeavyDegree = heavyDeg,
                    FormalCharge = info.Charge,
                    RingIds = atomRingMap.TryGetValue(idx, out var rList) ? rList.ToArray() : Array.Empty<int>()
                });
            }

            return new InteractivePreviewMap(pngW, pngH, extractionMol, atoms, bonds, rings, filteredHl);
        }
        catch
        {
            return null;
        }
    }

    /// <summary>
    /// Returns the atom index closest to <paramref name="imagePoint"/> within <paramref name="maxRadiusPx"/>, or <c>-1</c>.
    /// </summary>
    public int HitTestAtom(PointF imagePoint, float maxRadiusPx)
    {
        float bestDistSq = maxRadiusPx * maxRadiusPx;
        int bestIdx = -1;
        foreach (var a in Atoms)
        {
            float dx = a.ImageX - imagePoint.X;
            float dy = a.ImageY - imagePoint.Y;
            float d2 = dx * dx + dy * dy;
            if (d2 <= bestDistSq)
            {
                bestDistSq = d2;
                bestIdx = a.Index;
            }
        }
        return bestIdx;
    }

    public bool TryGetAtom(int atomIndex, out PreviewAtomInfo atom)
        => _atomByIndex.TryGetValue(atomIndex, out atom!);

    /// <summary>
    /// Returns the bond closest to <paramref name="imagePoint"/> within <paramref name="maxDistancePx"/>, or <c>null</c>.
    /// </summary>
    public PreviewBondInfo? HitTestBond(PointF imagePoint, float maxDistancePx)
    {
        float bestDistSq = maxDistancePx * maxDistancePx;
        PreviewBondInfo? bestBond = null;
        foreach (var b in Bonds)
        {
            if (!_atomByIndex.TryGetValue(b.AtomA, out var a) || !_atomByIndex.TryGetValue(b.AtomB, out var c))
                continue;

            float d2 = PointToSegmentDistanceSq(imagePoint.X, imagePoint.Y, a.ImageX, a.ImageY, c.ImageX, c.ImageY);
            if (d2 <= bestDistSq)
            {
                bestDistSq = d2;
                bestBond = b;
            }
        }
        return bestBond;
    }

    private static float PointToSegmentDistanceSq(float px, float py, float ax, float ay, float bx, float by)
    {
        float vx = bx - ax;
        float vy = by - ay;
        float wx = px - ax;
        float wy = py - ay;
        float lenSq = vx * vx + vy * vy;
        if (lenSq <= 1e-4f)
            return wx * wx + wy * wy;

        float t = (wx * vx + wy * vy) / lenSq;
        if (t < 0f) t = 0f;
        else if (t > 1f) t = 1f;

        float projX = ax + t * vx;
        float projY = ay + t * vy;
        float dx = px - projX;
        float dy = py - projY;
        return dx * dx + dy * dy;
    }

    /// <summary>
    /// Formats the selected atom indices as a compact 1-based exact atom highlight selector (e.g. <c>@5-10,13-15</c>).
    /// Highlights ONLY those exact atoms and bonds connecting them without matching other occurrences in the molecule.
    /// </summary>
    public string FormatExactAtomHighlight(IEnumerable<int> selectedAtomIndices)
    {
        var valid = new List<int>();
        foreach (var idx in selectedAtomIndices)
        {
            if (_atomByIndex.ContainsKey(idx))
                valid.Add(idx);
        }
        return RenderOptions.FormatAtomIndexSelector(valid);
    }

    /// <summary>
    /// Fast pure-graph check returning true when <paramref name="selectedAtomIndices"/> forms a single connected component of >= 2 atoms.
    /// </summary>
    public bool CanExtractAlignmentScaffold(IEnumerable<int> selectedAtomIndices)
    {
        var selected = new HashSet<int>();
        foreach (var idx in selectedAtomIndices)
        {
            if (_atomByIndex.ContainsKey(idx))
                selected.Add(idx);
        }
        return selected.Count >= 2 && PartitionConnectedComponents(selected).Count == 1;
    }

    /// <summary>
    /// Extracts a single connected SMILES/SMARTS alignment scaffold (>= 2 atoms) from the selected atoms,
    /// or returns <c>null</c> if the selection has fewer than 2 atoms or spans multiple disconnected fragments.
    /// </summary>
    public string? ExtractAlignmentScaffold(IEnumerable<int> selectedAtomIndices)
    {
        var selected = new HashSet<int>();
        foreach (var idx in selectedAtomIndices)
        {
            if (_atomByIndex.ContainsKey(idx))
                selected.Add(idx);
        }
        if (selected.Count < 2)
            return null;

        var components = PartitionConnectedComponents(selected);
        if (components.Count != 1)
            return null;

        var query = ExtractHighlightQuery(selected);
        if (string.IsNullOrWhiteSpace(query) || query.IndexOf(' ') >= 0)
            return null;
        return query;
    }

    /// <summary>
    /// Returns all atom indices whose centers lie inside <paramref name="imageRect"/>.
    /// </summary>
    public List<int> HitTestAtomsInRect(RectangleF imageRect)
    {
        var hits = new List<int>();
        foreach (var a in Atoms)
        {
            if (imageRect.Contains(a.ImageX, a.ImageY))
                hits.Add(a.Index);
        }
        return hits;
    }

    /// <summary>
    /// Returns all atom indices of the smallest SSSR ring containing <paramref name="atomIndex"/>,
    /// or a single-element array if the atom is acyclic.
    /// </summary>
    public int[] GetSmallestRingForAtom(int atomIndex)
    {
        if (!_atomByIndex.TryGetValue(atomIndex, out var atom) || atom.RingIds.Length == 0)
            return _atomByIndex.ContainsKey(atomIndex) ? [atomIndex] : Array.Empty<int>();

        int[]? best = null;
        foreach (var ringId in atom.RingIds)
        {
            if (ringId < 0 || ringId >= Rings.Count) continue;
            var candidate = Rings[ringId];
            if (best == null || candidate.Length < best.Length)
                best = candidate;
        }
        return best ?? [atomIndex];
    }

    /// <summary>
    /// Extracts a space-separated SMILES/SMARTS highlight query string from the selected atom indices.
    /// Connected fragments use concise Indigo SMILES whenever chemically valid and fall back to
    /// exact graph-built SMARTS for partial aromatic rings so selection never throws or fails.
    /// </summary>
    public string ExtractHighlightQuery(IEnumerable<int> selectedAtomIndices)
    {
        var selected = new HashSet<int>();
        foreach (var idx in selectedAtomIndices)
        {
            if (_atomByIndex.ContainsKey(idx))
                selected.Add(idx);
        }
        if (selected.Count == 0)
            return "";

        var components = PartitionConnectedComponents(selected);
        var tokens = new List<string>(components.Count);
        var seenTokens = new HashSet<string>(StringComparer.Ordinal);

        var session = MoleculeRenderer.GetSession();
        IndigoObject? parentMol = null;
        try
        {
            if (!string.IsNullOrWhiteSpace(_extractionMolOrSmiles))
            {
                try
                {
                    parentMol = session.Indigo.loadMolecule(_extractionMolOrSmiles);
                    try { parentMol.aromatize(); } catch { }
                }
                catch
                {
                    parentMol?.Dispose();
                    parentMol = null;
                }
            }

            foreach (var comp in components)
            {
                var token = ExtractSingleComponentQuery(session, parentMol, comp);
                if (!string.IsNullOrWhiteSpace(token) && seenTokens.Add(token!))
                    tokens.Add(token!);
            }
        }
        finally
        {
            try { parentMol?.Dispose(); } catch { }
        }

        return string.Join(" ", tokens);
    }

    private List<List<int>> PartitionConnectedComponents(HashSet<int> selected)
    {
        var visited = new HashSet<int>();
        var result = new List<List<int>>();

        foreach (var start in selected.OrderBy(i => i))
        {
            if (!visited.Add(start)) continue;
            var comp = new List<int>();
            var queue = new Queue<int>();
            queue.Enqueue(start);
            while (queue.Count > 0)
            {
                int u = queue.Dequeue();
                comp.Add(u);
                if (_adjacency.TryGetValue(u, out var neighbors))
                {
                    foreach (var (v, _) in neighbors)
                    {
                        if (selected.Contains(v) && visited.Add(v))
                            queue.Enqueue(v);
                    }
                }
            }
            comp.Sort();
            result.Add(comp);
        }
        return result;
    }

    private string? ExtractSingleComponentQuery(
        MoleculeRenderer.IndigoSession session,
        IndigoObject? parentMol,
        List<int> compAtoms)
    {
        if (compAtoms.Count == 0)
            return null;

        // 1. Single atom -> environment-aware SMARTS ([OX2H1], [OX1], [CX4H3], [nH1], [F], etc.) verified against parent
        if (compAtoms.Count == 1)
        {
            var atom = _atomByIndex[compAtoms[0]];
            var refined = FormatContextAwareSingleAtomSmarts(atom);
            if (!string.IsNullOrEmpty(refined) &&
                (parentMol == null || VerifySmartsMatchesAtom(session.Indigo, parentMol, refined, atom.Index)))
            {
                return refined;
            }
            return FormatSingleAtomSmarts(atom);
        }

        // 2. Multi-atom fragment -> prefer concise Indigo SMILES when chemically valid & verified against parent
        if (parentMol != null)
        {
            try
            {
                using var sub = parentMol.createSubmolecule(compAtoms.ToArray());
                try { sub.unhighlight(); } catch { }
                var smi = sub.smiles()?.Trim();
                if (!string.IsNullOrWhiteSpace(smi))
                {
                    int cxIdx = smi!.IndexOf(' ');
                    if (cxIdx > 0) smi = smi.Substring(0, cxIdx).Trim();
                }
                if (!string.IsNullOrWhiteSpace(smi) &&
                    smi!.IndexOf(' ') < 0 &&
                    smi.IndexOf('.') < 0 &&
                    VerifySmartsMatchesParent(session.Indigo, parentMol, smi))
                {
                    return smi;
                }
            }
            catch
            {
                // Expected for partial aromatic rings (e.g. 3 carbons of benzene) -> fall back to DFS SMARTS below
            }
        }

        // 3. Guaranteed never-fail DFS SMARTS builder for partial aromatic fragments and arbitrary selections
        var fallback = BuildGraphSmarts(compAtoms);
        if (!string.IsNullOrWhiteSpace(fallback) &&
            (parentMol == null || VerifySmartsMatchesParent(session.Indigo, parentMol, fallback)))
        {
            return fallback;
        }

        return fallback;
    }

    private static bool VerifySmartsMatchesParent(Indigo indigo, IndigoObject parentMol, string query)
    {
        try
        {
            using var q = indigo.loadSmarts(query);
            using var matcher = indigo.substructureMatcher(parentMol);
            using var m = matcher.match(q);
            return m != null;
        }
        catch
        {
            return false;
        }
    }

    private static bool VerifySmartsMatchesAtom(Indigo indigo, IndigoObject parentMol, string query, int targetAtomIndex)
    {
        try
        {
            using var q = indigo.loadSmarts(query);
            using var matcher = indigo.substructureMatcher(parentMol);
            foreach (IndigoObject m in matcher.iterateMatches(q))
            {
                using (m)
                {
                    foreach (IndigoObject qa in q.iterateAtoms())
                    {
                        using (qa)
                        {
                            using var mapped = m.mapAtom(qa);
                            if (mapped != null && mapped.index() == targetAtomIndex)
                                return true;
                        }
                    }
                }
            }
            return false;
        }
        catch
        {
            return false;
        }
    }

    private static string FormatContextAwareSingleAtomSmarts(PreviewAtomInfo atom)
    {
        string chargeSuffix = atom.FormalCharge > 0
            ? "+" + atom.FormalCharge.ToString(CultureInfo.InvariantCulture)
            : atom.FormalCharge < 0
                ? atom.FormalCharge.ToString(CultureInfo.InvariantCulture)
                : "";

        if (atom.IsAromatic)
        {
            string sym = atom.Symbol switch
            {
                "C" => "c",
                "N" => "n",
                "O" => "o",
                "S" => "s",
                "P" => "p",
                _ => atom.AtomicNumber > 0 ? $"#{atom.AtomicNumber};a" : "a"
            };
            if (sym is "c" or "n")
                return $"[{sym}H{atom.TotalHydrogens.ToString(CultureInfo.InvariantCulture)}{chargeSuffix}]";
            return $"[{sym}{chargeSuffix}]";
        }

        if (atom.FormalCharge != 0 && !string.IsNullOrEmpty(atom.Symbol) && atom.AtomicNumber > 0)
            return $"[{atom.Symbol}{chargeSuffix}]";

        // Halogens with standard valence 1 stay concise ([F], [Cl], [Br], [I])
        if (atom.Symbol is "F" or "Cl" or "Br" or "I" && atom.HeavyDegree <= 1 && atom.TotalHydrogens == 0)
            return $"[{atom.Symbol}]";

        int totalConn = atom.HeavyDegree + atom.TotalHydrogens;
        if (atom.Symbol is "C" or "N" or "O" or "S" or "P" && totalConn > 0)
        {
            if (atom.Symbol == "O" && totalConn == 1 && atom.TotalHydrogens == 0)
                return "[OX1]";
            return $"[{atom.Symbol}X{totalConn.ToString(CultureInfo.InvariantCulture)}H{atom.TotalHydrogens.ToString(CultureInfo.InvariantCulture)}]";
        }

        return FormatSingleAtomSmarts(atom);
    }

    private static string FormatSingleAtomSmarts(PreviewAtomInfo atom)
    {
        if (atom.IsAromatic)
        {
            return atom.Symbol switch
            {
                "C" => "[c]",
                "N" => "[n]",
                "O" => "[o]",
                "S" => "[s]",
                "P" => "[p]",
                _ => atom.AtomicNumber > 0 ? $"[#{atom.AtomicNumber};a]" : "[a]"
            };
        }

        if (!string.IsNullOrEmpty(atom.Symbol) && atom.AtomicNumber > 0)
            return $"[{atom.Symbol}]";

        return atom.AtomicNumber > 0 ? $"[#{atom.AtomicNumber}]" : "[*]";
    }

    private string BuildGraphSmarts(List<int> compAtoms)
    {
        var compSet = new HashSet<int>(compAtoms);
        var state = new Dictionary<int, int>(compAtoms.Count); // 0=unvisited, 1=visiting, 2=visited
        var treeChildren = new Dictionary<int, List<(int Child, PreviewBondInfo Bond)>>();
        var ringClosures = new Dictionary<int, List<(int ClosureId, PreviewBondInfo Bond, bool EmitBond)>>();
        int nextClosureId = 1;

        void DfsBuildTree(int u, int parent)
        {
            state[u] = 1;
            if (!treeChildren.ContainsKey(u))
                treeChildren[u] = new List<(int, PreviewBondInfo)>();

            if (_adjacency.TryGetValue(u, out var neighbors))
            {
                foreach (var (v, bond) in neighbors.OrderBy(n => n.Neighbor))
                {
                    if (!compSet.Contains(v) || v == parent) continue;

                    int vState = state.TryGetValue(v, out var s) ? s : 0;
                    if (vState == 0)
                    {
                        treeChildren[u].Add((v, bond));
                        DfsBuildTree(v, u);
                    }
                    else if (vState == 1)
                    {
                        // Back-edge -> ring closure between ancestor v and current u
                        int cid = nextClosureId++;
                        if (!ringClosures.TryGetValue(v, out var lv)) { lv = new(); ringClosures[v] = lv; }
                        if (!ringClosures.TryGetValue(u, out var lu)) { lu = new(); ringClosures[u] = lu; }
                        lv.Add((cid, bond, true));
                        lu.Add((cid, bond, false));
                    }
                }
            }
            state[u] = 2;
        }

        int root = compAtoms[0];
        DfsBuildTree(root, -1);

        var sb = new StringBuilder();
        void EmitSubtree(int u, PreviewBondInfo? incomingBond)
        {
            if (incomingBond != null)
                sb.Append(FormatBondSmarts(incomingBond));

            sb.Append(FormatGraphAtomSmarts(_atomByIndex[u]));

            if (ringClosures.TryGetValue(u, out var closures))
            {
                foreach (var (cid, bond, emitBond) in closures)
                {
                    if (emitBond)
                        sb.Append(FormatBondSmarts(bond));
                    sb.Append(cid < 10 ? cid.ToString(CultureInfo.InvariantCulture) : "%" + cid.ToString(CultureInfo.InvariantCulture));
                }
            }

            if (treeChildren.TryGetValue(u, out var children) && children.Count > 0)
            {
                for (int i = 0; i < children.Count; i++)
                {
                    bool wrap = i < children.Count - 1;
                    if (wrap) sb.Append('(');
                    EmitSubtree(children[i].Child, children[i].Bond);
                    if (wrap) sb.Append(')');
                }
            }
        }

        EmitSubtree(root, null);
        return sb.ToString();
    }

    private static string FormatGraphAtomSmarts(PreviewAtomInfo atom)
    {
        if (atom.IsAromatic)
        {
            return atom.Symbol switch
            {
                "C" => "c",
                "N" => "n",
                "O" => "o",
                "S" => "s",
                "P" => "p",
                _ => atom.AtomicNumber > 0 ? $"[#{atom.AtomicNumber};a]" : "[a]"
            };
        }

        return atom.Symbol switch
        {
            "C" or "N" or "O" or "S" or "P" or "F" or "Cl" or "Br" or "I" or "B" => atom.Symbol,
            _ => atom.AtomicNumber > 0 ? $"[#{atom.AtomicNumber}]" : "[*]"
        };
    }

    private static string FormatBondSmarts(PreviewBondInfo bond)
    {
        if (bond.IsAromatic || bond.Order == 4) return ":";
        return bond.Order switch
        {
            2 => "=",
            3 => "#",
            _ => "-"
        };
    }
}
