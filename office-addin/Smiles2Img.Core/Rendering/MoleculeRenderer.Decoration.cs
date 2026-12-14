using System;
using System.Collections.Generic;
using System.Globalization;
using Smiles2Img.Common;
using com.epam.indigo;

namespace Smiles2Img.Rendering;

public static partial class MoleculeRenderer
{
    private const string DarkAtomColorProperty = "s2i_dark_color";

    private static IndigoObject ReloadWithCipDescriptors(Indigo indigo, IndigoObject obj, bool isReaction, out string? cipKetJson)
    {
        cipKetJson = null;
        try
        {
            if (isReaction)
            {
                IndigoIter.ForEach(obj.iterateMolecules(), comp =>
                {
                    try { comp.addCIPStereoDescriptors(); } catch { }
                });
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
            if (JsonHelper.DeserializeObject(cipKetJson) is not Dictionary<string, object> root)
                return;

            var molNodes = ExtractKetMoleculeNodes(root);
            if (molNodes.Count == 0) return;

            if (!isReaction)
            {
                ApplyBondEzLabelsToMolecule(obj, molNodes[0]);
                return;
            }

            int compIdx = 0;
            IndigoIter.ForEach(obj.iterateMolecules(), comp =>
            {
                if (compIdx < molNodes.Count)
                    ApplyBondEzLabelsToMolecule(comp, molNodes[compIdx]);
                compIdx++;
            });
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
        IndigoIter.ForEach(mol.iterateAtoms(), a =>
        {
            var p = a.xyz();
            atomPositions[a.index()] = (p[0], p[1]);
        });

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
        IndigoIter.ForEach(rxn.iterateMolecules(), comp =>
        {
            HashSet<int>? hl = null;
            highlightedByComp?.TryGetValue(compIdx, out hl);
            ApplyDarkPastelColors(comp, hl);
            compIdx++;
        });
    }

    private static void ApplyDarkPastelColors(IndigoObject mol, HashSet<int>? highlightedAtoms)
    {
        try
        {
            IndigoIter.ForEach(mol.iterateAtoms(), a =>
            {
                int idx = a.index();
                if (highlightedAtoms != null && highlightedAtoms.Contains(idx))
                    return;

                var rgb = GetDarkPastelRgbForElement(a.symbol());
                if (rgb == null) return;

                using var sg = mol.addDataSGroup(new[] { idx }, Array.Empty<int>(), DarkAtomColorProperty, rgb);
                sg.setSGroupDisplay("detached");
            });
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
}
