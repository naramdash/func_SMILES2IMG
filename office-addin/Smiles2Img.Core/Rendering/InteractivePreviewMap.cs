using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;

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
public sealed partial class InteractivePreviewMap
{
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

}
