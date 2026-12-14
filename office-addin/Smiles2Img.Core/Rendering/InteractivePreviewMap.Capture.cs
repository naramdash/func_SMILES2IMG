using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using com.epam.indigo;

namespace Smiles2Img.Rendering;

public sealed partial class InteractivePreviewMap
{
    private static readonly Regex SvgSizeRegex = new(
        @"width=""([0-9.]+)""\s+height=""([0-9.]+)""",
        RegexOptions.Compiled | RegexOptions.CultureInvariant);

    private static readonly Regex SvgMatrixRegex = new(
        @"transform=""matrix\(\s*([0-9eE.+\-]+)\s*,\s*0\s*,\s*0\s*,\s*([0-9eE.+\-]+)\s*,\s*([0-9eE.+\-]+)\s*,\s*([0-9eE.+\-]+)\s*\)""",
        RegexOptions.Compiled | RegexOptions.CultureInvariant);

    private static bool TryReadPngDimensions(byte[] pngBytes, out int width, out int height)
    {
        width = 0;
        height = 0;
        // PNG header: 8-byte signature + 4-byte IHDR length + "IHDR" (4 bytes) + uint32 BE width + uint32 BE height = 24 bytes
        if (pngBytes.Length < 24 ||
            pngBytes[0] != 0x89 || pngBytes[1] != 0x50 || pngBytes[2] != 0x4E || pngBytes[3] != 0x47 ||
            pngBytes[12] != (byte)'I' || pngBytes[13] != (byte)'H' || pngBytes[14] != (byte)'D' || pngBytes[15] != (byte)'R')
        {
            return false;
        }
        width = (pngBytes[16] << 24) | (pngBytes[17] << 16) | (pngBytes[18] << 8) | pngBytes[19];
        height = (pngBytes[20] << 24) | (pngBytes[21] << 16) | (pngBytes[22] << 8) | pngBytes[23];
        return width > 0 && height > 0;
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

        if (!TryReadPngDimensions(pngBytes, out int pngW, out int pngH) || pngW <= 0 || pngH <= 0)
            return null;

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
            IndigoIter.ForEach(clone.iterateAtoms(), a =>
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
            });

            if (rawCoords.Count == 0)
                return null;

            // Compute average 2D bond length in world coords (Indigo normalizes coordinates by avg bond length)
            double bondLenSum = 0;
            int bondLenCount = 0;
            IndigoIter.ForEach(clone.iterateBonds(), b =>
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
            });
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
            IndigoIter.ForEach(clone.iterateBonds(), b =>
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
                    return;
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
            });

            var rings = new List<int[]>();
            var atomRingMap = new Dictionary<int, List<int>>();
            try
            {
                IndigoIter.ForEach(clone.iterateSSSR(), ring =>
                {
                    var rAtoms = new List<int>();
                    IndigoIter.ForEach(ring.iterateAtoms(), ra =>
                    {
                        int rIdx = ra.index();
                        if (!hasHeavyAtom || (rawCoords.TryGetValue(rIdx, out var rc) && rc.AtomicNum != 1))
                            rAtoms.Add(rIdx);
                    });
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
                });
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
}
