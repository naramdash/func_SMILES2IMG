using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using com.epam.indigo;

namespace Smiles2Img.Rendering;

public sealed partial class InteractivePreviewMap
{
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

        using var lease = MoleculeRenderer.BorrowSession();
        var session = lease.Session;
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
        return BuildGraphSmarts(compAtoms);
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
            return IndigoIter.Any(matcher.iterateMatches(q), m =>
                IndigoIter.Any(q.iterateAtoms(), qa =>
                {
                    using var mapped = m.mapAtom(qa);
                    return mapped != null && mapped.index() == targetAtomIndex;
                }));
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
