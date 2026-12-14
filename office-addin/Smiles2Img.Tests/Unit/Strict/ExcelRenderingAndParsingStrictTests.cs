using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using ExcelDna.Integration;
using Smiles2Img;
using static Smiles2Img.Tests.TestAssert;
using static Smiles2Img.Tests.Unit.Strict.AuthoritativeChemistryData;
using Smiles2Img.Rendering;
using Smiles2Img.Excel.Formulas;

namespace Smiles2Img.Tests.Unit.Strict;

/// <summary>
/// Functional Unit 1: Structure Parsing, Validation, 2D PNG/SVG Rendering, Reaction SMILES,
/// RenderOptions / ColorHelper / Transform / Pixel-Level &amp; Adversarial Input Guardrails.
/// </summary>
internal static class ExcelRenderingAndParsingStrictTests
{
    public static void RunAll()
    {
        int cases = 0;

        // 1. Render all 126 authoritative real compounds to PNG (verify PNG signature & IHDR dimensions)
        foreach (var c in CuratedCompounds)
        {
            var png = MoleculeRenderer.Render(c.Smiles, RenderOptions.Default);
            AssertValidPng(png, $"PNG:{c.Name}");
            cases++;
        }

        // 2. Render 40 diverse curated compounds to lossless Vector SVG
        foreach (var c in CuratedCompounds.Take(40))
        {
            var svg = MoleculeRenderer.RenderSvg(c.Smiles, RenderOptions.Default);
            Check(!string.IsNullOrWhiteSpace(svg) && svg!.Contains("<svg") && svg.Contains("</svg>"),
                $"SVG:{c.Name} valid XML markup");
            cases++;
        }

        // 3. Reaction SMILES (>>, >reagent>, multi-component, atom-mapped, styled) — PNG & SVG
        (string Label, string Rxn, RenderOptions Opts)[] reactionCases =
        [
            ("Fischer esterification", "CC(=O)O.OCC>>CC(=O)OCC.O", RenderOptions.Default),
            ("Fischer with H+ catalyst", "CC(=O)O.OCC>[H+]>CC(=O)OCC.O", RenderOptions.Default),
            ("Aspirin synthesis", "Oc1ccccc1C(=O)O.CC(=O)OC(=O)C>>CC(=O)Oc1ccccc1C(=O)O.CC(=O)O", RenderOptions.Default),
            ("Paracetamol synthesis", "Nc1ccc(O)cc1.CC(=O)OC(=O)C>>CC(=O)Nc1ccc(O)cc1.CC(=O)O", RenderOptions.Default),
            ("Amide coupling", "CC(=O)O.NCC>>CC(=O)NCC.O", RenderOptions.Default),
            ("Suzuki coupling", "Brc1ccccc1.OB(O)c1ccc(C)cc1>[Pd]>Cc1ccc(-c2ccccc2)cc1", RenderOptions.Default),
            ("SN2 substitution", "CCBr.[OH-]>>CCO.[Br-]", RenderOptions.Default),
            ("Oxidation to aldehyde", "CCO>[O]>CC=O", RenderOptions.Default),
            ("Ketone reduction", "CC(=O)C>[Na+].[BH4-]>CC(C)O", RenderOptions.Default),
            ("Diels-Alder", "C=CC=C.C=C>>C1=CCCCC1", RenderOptions.Default),
            ("Atom-mapped SN2", "[CH3:1][Br:2].[OH-:3]>>[CH3:1][OH:3].[Br-:2]", RenderOptions.Default),
            ("Unbalanced product only", ">>CCO", RenderOptions.Default),
            ("Unbalanced reactant only", "CCO>>", RenderOptions.Default),
            ("Prefix SMILES: reaction", "SMILES:CC(=O)O.OCC>>CC(=O)OCC.O", RenderOptions.Default),
            ("Reaction B&W ACS", "CC(=O)O.OCC>>CC(=O)OCC.O", RenderOptions.Parse("theme=bw")),
            ("Reaction White BG", "CC(=O)O.OCC>>CC(=O)OCC.O", RenderOptions.Parse("bg=white")),
            ("Reaction Dark Mode", "CC(=O)O.OCC>[H+]>CC(=O)OCC.O", RenderOptions.Parse("theme=dark bg=#0F172A")),
            ("Reaction Custom Ink", "Oc1ccccc1C(=O)O.CC(=O)OC(=O)C>>CC(=O)Oc1ccccc1C(=O)O", RenderOptions.Parse("bg=white ink=#1E40AF")),
            ("Reaction with highlight", "Oc1ccccc1C(=O)O.CC(=O)OC(=O)C>>CC(=O)Oc1ccccc1C(=O)O", RenderOptions.Parse(null, "c1ccccc1")),
            ("Reaction unfold H", "CCO>>CC=O", RenderOptions.Parse("label=h")),
            ("Reaction all-C", "CCO>>CC=O", RenderOptions.Parse("carbon=all")),
            ("Reaction atom numbers", "CC(=O)O.OCC>>CC(=O)OCC.O", RenderOptions.Parse("label=num")),
            ("Reaction stereo labels", "C[C@H](O)C(=O)O>>C[C@H](O)C(=O)OC", RenderOptions.Parse("label=stereo")),
            ("Reaction custom hex bg", "CC(=O)O.OCC>>CC(=O)OCC.O", RenderOptions.Parse("theme=bw bg=#FEF3C7")),
            ("Reaction TryRenderStructure", "CC(=O)O.OCC>[H+]>CC(=O)OCC.O", RenderOptions.Default)
        ];

        foreach (var (label, rxn, opts) in reactionCases)
        {
            var png = MoleculeRenderer.Render(rxn, opts);
            AssertValidPng(png, $"RxnPNG:{label}");
            cases++;

            var svg = MoleculeRenderer.RenderSvg(rxn, opts);
            Check(!string.IsNullOrWhiteSpace(svg) && svg!.Contains("<svg"), $"RxnSVG:{label}");
            cases++;
        }

        // 4. Strict InChI & KET rendering round-trips (30 compounds × 2 formats = 60 cases)
        foreach (var c in CuratedCompounds.Where(x => x.CheckInchiParity).Take(30))
        {
            var inchi = MoleculeRenderer.TryConvertToInchi(c.Smiles);
            Check(!string.IsNullOrWhiteSpace(inchi), $"InChI conv:{c.Name}");
            var pngInchi = MoleculeRenderer.Render(inchi!, RenderOptions.Default);
            AssertValidPng(pngInchi, $"InChI-PNG:{c.Name}");
            cases++;

            var ket = MoleculeRenderer.TryConvertToKet(c.Smiles);
            Check(!string.IsNullOrWhiteSpace(ket) && MoleculeRenderer.IsKet(ket), $"KET conv:{c.Name}");
            var pngKet = MoleculeRenderer.RenderKet(ket!, RenderOptions.Default);
            AssertValidPng(pngKet, $"KET-PNG:{c.Name}");
            cases++;
        }

        // 5. RenderOptions.TryParse & ColorHelper strict v2 matrix (100+ cases)
        foreach (var transStyle in new[] { "", " ", "bg=trans", "bg=TRANS", "theme=color bg=trans" })
        {
            Check(RenderOptions.TryParse(transStyle, null, out var opt, out _), $"Transparent style '{transStyle}' succeeds");
            Check(opt.Background == "transparent", $"BG '{transStyle}' -> transparent, got '{opt.Background}'");
            cases++;
        }

        (string Input, string ExpectedNorm, double R, double G, double B)[] validStrictColors =
        [
            ("white", "white", 1.0, 1.0, 1.0),
            ("WHITE", "white", 1.0, 1.0, 1.0),
            ("black", "black", 0.0, 0.0, 0.0),
            ("#FF0000", "#ff0000", 1.0, 0.0, 0.0),
            ("#00FF00", "#00ff00", 0.0, 1.0, 0.0),
            ("#0000FF", "#0000ff", 0.0, 0.0, 1.0),
            ("#F0A", "#f0a", 1.0, 0.0, 170.0 / 255.0),
            ("#1E293B", "#1e293b", 30.0 / 255.0, 41.0 / 255.0, 59.0 / 255.0),
            ("#1E40AF", "#1e40af", 30.0 / 255.0, 64.0 / 255.0, 175.0 / 255.0),
            ("#DC2626", "#dc2626", 220.0 / 255.0, 38.0 / 255.0, 38.0 / 255.0),
            ("#0F766E", "#0f766e", 15.0 / 255.0, 118.0 / 255.0, 110.0 / 255.0),
            ("aliceblue", "aliceblue", 240.0 / 255.0, 248.0 / 255.0, 1.0),
            ("navy", "navy", 0.0, 0.0, 128.0 / 255.0),
            ("gold", "gold", 1.0, 215.0 / 255.0, 0.0),
            ("teal", "teal", 0.0, 128.0 / 255.0, 128.0 / 255.0)
        ];
        foreach (var (inp, norm, er, eg, eb) in validStrictColors)
        {
            Check(ColorHelper.TryNormalizeStrictColor(inp, out var actualNorm) && actualNorm == norm,
                $"ColorHelper.TryNormalizeStrictColor('{inp}') == '{norm}', got '{actualNorm}'");
            Check(ColorHelper.TryGetRgb(actualNorm, out var r, out var g, out var b), $"ColorHelper.TryGetRgb('{actualNorm}') succeeded");
            Check(Math.Abs(r - er) < 0.01 && Math.Abs(g - eg) < 0.01 && Math.Abs(b - eb) < 0.01,
                $"ColorHelper RGB '{inp}': expected ({er:F2},{eg:F2},{eb:F2}), got ({r:F2},{g:F2},{b:F2})");
            cases++;
        }

        // Strict color rejection (no bare hex, no "light" pseudo-color, no transparent/unknown)
        foreach (var badColor in new[] { "", " ", "00FF00", "FFFF00", "light", "trans", "transparent", "none", "notacolor", "#12", "#12345", "#1234567", "#GGGGGG" })
        {
            Check(!ColorHelper.TryNormalizeStrictColor(badColor, out _), $"ColorHelper.TryNormalizeStrictColor MUST reject '{badColor}'");
            cases++;
        }

        // Style & highlight v2 key=value parsing matrix
        (string? Style, string? Highlight, string Bg, bool Color, bool Num, bool Stereo, bool H, bool AllCarbons, string? BaseColor, string? Hl, string? ExpectedTr)[] optionMatrix =
        [
            (null, null, "transparent", true, false, false, false, false, null, null, null),
            ("", "", "transparent", true, false, false, false, false, null, null, null),
            ("   ", "   ", "transparent", true, false, false, false, false, null, null, null),
            ("theme=color", null, "transparent", true, false, false, false, false, null, null, null),
            ("theme=bw", null, "transparent", false, false, false, false, false, null, null, null),
            ("theme=dark", null, "transparent", true, false, false, false, false, "white", null, null),
            ("theme=dark bg=#0F172A", null, "#0f172a", true, false, false, false, false, "white", null, null),
            ("bg=#0F172A theme=dark", null, "#0f172a", true, false, false, false, false, "white", null, null),
            ("theme=bw ink=white bg=#0F172A", null, "#0f172a", false, false, false, false, false, "white", null, null),
            ("theme=dark ink=#38BDF8", null, "transparent", true, false, false, false, false, "#38bdf8", null, null),
            ("ink=#38BDF8 theme=dark", null, "transparent", true, false, false, false, false, "white", null, null),
            ("theme=bw theme=color", null, "transparent", true, false, false, false, false, null, null, null),
            ("bg=white ink=#1E40AF", null, "white", true, false, false, false, false, "#1e40af", null, null),
            ("bg=white ink=navy", null, "white", true, false, false, false, false, "navy", null, null),
            ("bg=white bg=trans", null, "transparent", true, false, false, false, false, null, null, null),
            ("label=num", null, "transparent", true, true, false, false, false, null, null, null),
            ("label=stereo", null, "transparent", true, false, true, false, false, null, null, null),
            ("label=h", null, "transparent", true, false, false, true, false, null, null, null),
            ("carbon=all", null, "transparent", true, false, false, false, true, null, null, null),
            ("carbon=all label=num,stereo,h", null, "transparent", true, true, true, true, true, null, null, null),
            ("label=num label=stereo label=h", null, "transparent", true, true, true, true, false, null, null, null),
            ("theme=bw carbon=all label=num,stereo,h rot=90", null, "transparent", false, true, true, true, true, null, null, "rot90"),
            ("theme=bw label=num,stereo rot=180", null, "transparent", false, true, true, false, false, null, null, "rot180"),
            ("theme=bw label=num,h rot=270", null, "transparent", false, true, false, true, false, null, null, "rot270"),
            ("rot=0", null, "transparent", true, false, false, false, false, null, null, null),
            ("rot=30 rot=90", null, "transparent", true, false, false, false, false, null, null, "rot90"),
            (null, "c1ccccc1", "transparent", true, false, false, false, false, null, "c1ccccc1", null),
            ("theme=bw", "[CX3](=O)[OX2H1]", "transparent", false, false, false, false, false, null, "[CX3](=O)[OX2H1]", null),
            ("rot=90", "[#7;a]", "transparent", true, false, false, false, false, null, "[#7;a]", "rot90"),
            ("bg=white theme=color label=num rot=270", "c1ccccc1", "white", true, true, false, false, false, null, "c1ccccc1", "rot270")
        ];

        foreach (var m in optionMatrix)
        {
            Check(RenderOptions.TryParse(m.Style, m.Highlight, out var opt, out var err),
                $"RenderOptions.TryParse('{m.Style}', '{m.Highlight}') failed: {err}");
            Check(opt.Background == m.Bg, $"Opt.Background mismatch for '{m.Style}': expected '{m.Bg}', got '{opt.Background}'");
            Check(opt.Color == m.Color, $"Opt.Color mismatch for '{m.Style}'");
            Check(opt.AtomNumbers == m.Num, $"Opt.Num mismatch for '{m.Style}'");
            Check(opt.StereoLabels == m.Stereo, $"Opt.Stereo mismatch for '{m.Style}'");
            Check(opt.UnfoldHydrogens == m.H, $"Opt.H mismatch for '{m.Style}'");
            Check(opt.AllCarbons == m.AllCarbons, $"Opt.AllCarbons mismatch for '{m.Style}'");
            Check(opt.BaseColor == m.BaseColor, $"Opt.BaseColor mismatch: expected '{m.BaseColor}', got '{opt.BaseColor}'");
            Check(opt.HighlightQuery == m.Hl, $"Opt.Hl mismatch: expected '{m.Hl}', got '{opt.HighlightQuery}'");
            Check(opt.Transform == m.ExpectedTr, $"Opt.Transform mismatch: expected '{m.ExpectedTr}', got '{opt.Transform}'");
            cases++;
        }

        // Strict v2 rejection matrix: bare flags, legacy aliases, wrong delimiters, invalid values -> TryParse == false
        string[] rejectedStyles =
        [
            "bw", "color", "dark", "white", "mono", "monochrome", "grayscale", "black", "cpk", "light",
            "num", "idx", "stereo", "chiral", "h", "unfoldh", "all-c", "carbon",
            "thin", "bold", "compact", "hd", "rot90", "rot180", "flip", "flipx", "flipy",
            "hl:c1ccccc1", "highlight:c1ccccc1", "hl(#2563EB):c1ccccc1", "align:c1ccccc1",
            "line=#16A34A", "base=navy", "dpi=300", "thickness=2.0", "bond=100",
            "theme=mono", "theme=white", "theme=", "=bw",
            "bg=FFFF00", "bg=transparent", "bg=none", "bg=clear", "bg=nobg", "bg=light", "bg=bogus",
            "ink=trans", "ink=FFFFFF", "ink=bogus",
            "hl-color=trans", "hl-color=2563EB", "hl-color=bogus",
            "label=", "label=num,", "label=,stereo", "label=num,,h", "label=idx", "label=chiral", "label=all-c",
            "preset=", "preset=bogus", "carbon=", "carbon=auto", "spacing=9", "spacing=36", "margin=-1", "margin=81",
            "weight=heavy", "weight=0.4", "weight=3.1", "size=large", "size=29", "size=201",
            "rot=abc", "rot=NaN", "rot=Infinity", "rot=3601", "rot=-3601",
            "align=", "unknown=1",
            "theme=bw,label=num", "theme=bw;label=num", "theme=bw|label=num", "theme=bw+label=num"
        ];
        foreach (var badSt in rejectedStyles)
        {
            Check(!RenderOptions.TryParse(badSt, null, out _, out var errMsg) && !string.IsNullOrWhiteSpace(errMsg),
                $"Strict v2 TryParse MUST reject '{badSt}'");
            cases++;
        }

        // Functions.TryParseOptions Excel type enforcement (reject bool/number, accept ExcelMissing/ExcelEmpty, propagate ExcelError)
        Check(Functions.TryParseOptions("SMILES2IMG", ExcelMissing.Value, ExcelEmpty.Value, out var missingOpt, out _) &&
              missingOpt.Background == "transparent" && missingOpt.Color && missingOpt.HighlightQueries.Count == 0,
            "TryParseOptions accepts ExcelMissing & ExcelEmpty cleanly");
        foreach (var nonStr in new object[] { false, true, 0.0, 1.0, 90.0 })
        {
            Check(!Functions.TryParseOptions("SMILES2IMG", nonStr, null, out _, out var e1) && Equals(e1, ExcelError.ExcelErrorValue),
                $"TryParseOptions rejects non-string style '{nonStr}' -> #VALUE!");
            Check(!Functions.TryParseOptions("SMILES2IMG", null, nonStr, out _, out var e2) && Equals(e2, ExcelError.ExcelErrorValue),
                $"TryParseOptions rejects non-string highlight '{nonStr}' -> #VALUE!");
            cases += 2;
        }
        Check(!Functions.TryParseOptions("SMILES2IMG", ExcelError.ExcelErrorNA, null, out _, out var errP1) && Equals(errP1, ExcelError.ExcelErrorNA),
            "TryParseOptions propagates ExcelError from style");
        Check(!Functions.TryParseOptions("SMILES2IMG", null, ExcelError.ExcelErrorRef, out _, out var errP2) && Equals(errP2, ExcelError.ExcelErrorRef),
            "TryParseOptions propagates ExcelError from highlight");
        cases += 3;

        // Render key style permutations on Aspirin & Ibuprofen
        (string Style, string? Hl)[] styleShowcase =
        [
            ("bg=white theme=color", null),
            ("bg=white theme=bw", null),
            ("bg=#0F172A theme=dark", null),
            ("bg=white ink=#1E40AF", null),
            ("bg=white label=num", null),
            ("bg=white label=stereo", null),
            ("bg=white label=h", null),
            ("bg=white carbon=all", null),
            ("preset=acs", null),
            ("preset=acs-color", null),
            ("preset=wiley", null),
            ("preset=patent", null),
            ("preset=textbook", null),
            ("preset=expanded", null),
            ("preset=slide", null),
            ("preset=dark bg=#0F172A", null),
            ("preset=dark-mono bg=#0F172A", null),
            ("bg=white theme=bw label=stereo", null),
            ("bg=white theme=bw label=num,h", null),
            ("bg=white", "c1ccccc1"),
            ("bg=white theme=bw", "C(=O)O")
        ];
        foreach (var (st, hl) in styleShowcase)
        {
            var opt = RenderOptions.Parse(st, hl);
            AssertValidPng(MoleculeRenderer.Render("CC(=O)Oc1ccccc1C(=O)O", opt), $"StyleRender:{st}|{hl}");
            cases++;
        }
        foreach (var rotDeg in new[] { "90", "180", "270" })
        {
            var opt = RenderOptions.Parse($"label=stereo rot={rotDeg}");
            AssertValidPng(MoleculeRenderer.Render("CC(C)Cc1ccc([C@@H](C)C(=O)O)cc1", opt), $"RotRender:{rotDeg}");
            cases++;
        }

        // 6. Pixel-level verification (transparent vs opaque white vs dark background vs highlighted ink)
        {
            var transPng = MoleculeRenderer.Render("c1ccccc1", RenderOptions.Parse("bg=trans theme=color"));
            using (var ms = new MemoryStream(transPng))
            using (var bmp = new Bitmap(ms))
                Check(bmp.GetPixel(0, 0).A == 0, "Transparent BG corner pixel must have Alpha == 0");
            cases++;

            var whitePng = MoleculeRenderer.Render("c1ccccc1", RenderOptions.Parse("bg=white theme=color"));
            using (var ms = new MemoryStream(whitePng))
            using (var bmp = new Bitmap(ms))
            {
                var px = bmp.GetPixel(0, 0);
                Check(px.A == 255 && px.R == 255 && px.G == 255 && px.B == 255, "White BG corner pixel must be opaque white");
            }
            cases++;

            var darkPng = MoleculeRenderer.Render("c1ccccc1", RenderOptions.Parse("bg=#0F172A theme=dark"));
            using (var ms = new MemoryStream(darkPng))
            using (var bmp = new Bitmap(ms))
            {
                var px = bmp.GetPixel(0, 0);
                Check(px.A == 255 && px.R == 15 && px.G == 23 && px.B == 42, "Dark BG corner pixel must match #0F172A");
            }
            cases++;

            var plainAspirin = MoleculeRenderer.Render("CC(=O)Oc1ccccc1C(=O)O", RenderOptions.Parse("bg=white theme=bw"));
            var hlAspirin = MoleculeRenderer.Render("CC(=O)Oc1ccccc1C(=O)O", RenderOptions.Parse("bg=white theme=bw", "c1ccccc1"));
            Check(!plainAspirin.SequenceEqual(hlAspirin), "Highlighted PNG bytes must differ from unhighlighted B&W PNG");
            cases++;
        }

        // 7. Adversarial & Invalid input guardrails (50+ cases — every single one MUST fail cleanly)
        string[] invalidRenderInputs =
        [
            "", "   ", "\t\r\n",
            "(", ")", "(()", "())", "C()", "CC(=O", "CC(=O))O", "[", "]", "[[C]]", "C[", "C]", "C[]C",
            "c1ccccc", "c1ccccc2", "C1CCC", "C12CCC1",
            "C(C)(C)(C)(C)C",               // pentavalent neutral carbon
            "C(=O)(=O)(=O)C",               // hexavalent carbon
            "O(C)(C)C",                     // trivalent neutral oxygen
            "F(C)C",                        // divalent neutral fluorine
            "Cl(C)C",                       // divalent neutral chlorine (invalid even valence)
            "CC1CC2CC3(C)OO4C(O2)(C1C(=O)O3)C(C)CC4", // invalid trivalent O in broken Artemisinin SMILES
            ">>", ">>>", " > > ", "CCO>", ">CCO", "C(C)(C)(C)(C)C>>CCO", "CCO>>C(C)(C)(C)(C)C", "c1ccccc>>CCO", "CCO>>c1ccccc",
            "NotASmilesAtAll123", "Hello World!", "Aspirin", "50-78-2", "123456", "===INVALID===",
            "InChI=1S/INVALID/STRUCTURE", "InChI=1S/", "1S/broken",
            "{\"root\": \"not_valid_ket\"}", "{broken json",
            "C===C", "C##C", "C..C", "c1ccczc1", "[Zz]", "[C:abc]", "[C@?]", "C--C", "C==C",
            new string('C', 16385),         // exceeds MaxStructureInputLength (16,384)
            "SMILES:", "SMILES:   ", "SMILES:c1ccccc"
        ];

        foreach (var bad in invalidRenderInputs)
        {
            bool threw = false;
            try
            {
                var norm = MoleculeRenderer.Normalize(bad);
                _ = MoleculeRenderer.Render(norm, RenderOptions.Default);
            }
            catch (InvalidSmilesException)
            {
                threw = true;
            }
            catch (Exception)
            {
                threw = true;
            }
            Check(threw, $"Invalid input MUST be rejected by Normalize/Render: '{(bad.Length > 40 ? bad.Substring(0, 40) + "..." : bad)}'");
            cases++;
        }

        // Strict IsKet format checks & malformed KET inputs rejected by RenderKet
        string[] nonKetFormatInputs = ["", "   ", "CCO", "InChI=1S/C2H6O/c1-2-3/h3H,2H2,1H3", "{}", "{\"foo\":1}"];
        foreach (var nonKet in nonKetFormatInputs)
        {
            Check(!MoleculeRenderer.IsKet(nonKet), $"IsKet MUST be false for non-KET: '{nonKet}'");
            cases++;
        }
        string[] malformedKetInputs = ["", "   ", "{}", "{\"foo\":1}", "{\"root\":{}}", "{broken"];
        foreach (var badKet in malformedKetInputs)
        {
            var res = MoleculeRenderer.RenderKet(badKet, RenderOptions.Default);
            Check(res == null, $"Malformed KET MUST return null from RenderKet: '{badKet}'");
            cases++;
        }

        // 8. v2.0.0 Feature Upgrades: SAR align=<SMARTS>, multi-query [highlight] + hl-color=, rot=<deg>, weight=/size=, strict diagnostics
        {
            // 8A. Multi-query highlight + custom highlight color
            var optMultiHl = RenderOptions.Parse("bg=white theme=bw", "c1ccccc1 C(=O)O");
            Check(optMultiHl.HighlightQueries.Count == 2 &&
                  optMultiHl.HighlightQueries[0] == "c1ccccc1" &&
                  optMultiHl.HighlightQueries[1] == "C(=O)O",
                "Multi-query [highlight] parses both space-separated queries cleanly");
            var singleHlPng = MoleculeRenderer.Render("CC(=O)Oc1ccccc1C(=O)O", RenderOptions.Parse("bg=white theme=bw", "c1ccccc1"));
            var multiHlPng = MoleculeRenderer.Render("CC(=O)Oc1ccccc1C(=O)O", optMultiHl);
            AssertValidPng(multiHlPng, "MultiHlAspirin");
            Check(!singleHlPng.SequenceEqual(multiHlPng), "Multi-query highlight PNG differs from single-query highlight PNG");
            cases += 2;

            var optBlueHl = RenderOptions.Parse("bg=white theme=bw hl-color=#2563EB", "c1ccccc1");
            Check(optBlueHl.HighlightColor == "#2563eb" && optBlueHl.HighlightQuery == "c1ccccc1",
                $"hl-color=#2563EB parsed color='{optBlueHl.HighlightColor}', query='{optBlueHl.HighlightQuery}'");
            var blueHlPng = MoleculeRenderer.Render("CC(=O)Oc1ccccc1C(=O)O", optBlueHl);
            AssertValidPng(blueHlPng, "BlueHlAspirin");
            Check(!singleHlPng.SequenceEqual(blueHlPng), "Custom blue highlight color PNG differs from default red highlight");

            var optNamedHl = RenderOptions.Parse("bg=white theme=bw hl-color=green", "c1ccccc1");
            Check(optNamedHl.HighlightColor == "green", $"hl-color=green parsed: '{optNamedHl.HighlightColor}'");
            AssertValidPng(MoleculeRenderer.Render("CC(=O)Oc1ccccc1C(=O)O", optNamedHl), "GreenHlAspirin");
            cases += 2;

            // 8B. SAR scaffold alignment (align=<SMARTS> preserving exact chemical case, unmatched no-op, stereo preservation)
            var optAlignStyle = RenderOptions.Parse("bg=white label=stereo align=c1ccccc1C(=O)O");
            Check(optAlignStyle.AlignScaffold == "c1ccccc1C(=O)O", $"AlignScaffold in style: '{optAlignStyle.AlignScaffold}'");
            var alignedAspirin = MoleculeRenderer.Render("CC(=O)Oc1ccccc1C(=O)O", optAlignStyle);
            var alignedIbuprofen = MoleculeRenderer.Render("CC(C)Cc1ccc([C@@H](C)C(=O)O)cc1", RenderOptions.Parse("bg=white label=stereo align=c1ccccc1"));
            var unmatchedAligned = MoleculeRenderer.Render("CCO", optAlignStyle);
            AssertValidPng(alignedAspirin, "AlignedAspirin");
            AssertValidPng(alignedIbuprofen, "AlignedIbuprofen");
            AssertValidPng(unmatchedAligned, "UnmatchedAlignFallback");
            Check(optAlignStyle.ToKeyString().Contains("ALN-"), $"ToKeyString includes ALN hash: {optAlignStyle.ToKeyString()}");
            cases += 4;

            // 8C. Arbitrary planar rotation (rot=30, rot=-45, rot=135, rot=45.5) + last-wins rule
            foreach (var (deg, expectedTr) in new[] { ("30", "rot30"), ("-45", "rot-45"), ("135", "rot135"), ("45.5", "rot45.5") })
            {
                var rotOpt = RenderOptions.Parse($"bg=white label=stereo rot={deg}");
                Check(rotOpt.Transform == expectedTr, $"Arbitrary rotation parsed: expected '{expectedTr}', got '{rotOpt.Transform}'");
                AssertValidPng(MoleculeRenderer.Render("CC(C)Cc1ccc([C@@H](C)C(=O)O)cc1", rotOpt), $"ArbRot:{deg}");
                cases++;
            }
            var rotLastWins = RenderOptions.Parse("bg=white theme=bw rot=30 rot=90");
            var rot90Opt = RenderOptions.Parse("bg=white theme=bw rot=90");
            Check(rotLastWins.Transform == "rot90" && rotLastWins.ToKeyString() == rot90Opt.ToKeyString(),
                "Duplicate rot= follows CSS last-wins semantics");
            cases++;

            // 8D. Line weight & resolution size presets (weight=thin|normal|bold, size=compact|normal|hd)
            var optThin = RenderOptions.Parse("bg=white weight=thin");
            var optWeightNormal = RenderOptions.Parse("bg=white weight=normal");
            var optBold = RenderOptions.Parse("bg=white weight=bold");
            var optCompact = RenderOptions.Parse("bg=white size=compact");
            var optSizeNormal = RenderOptions.Parse("bg=white size=normal");
            var optHd = RenderOptions.Parse("bg=white size=hd");
            Check(optThin.RelativeThickness == 1.0 && optWeightNormal.RelativeThickness == null && optBold.RelativeThickness == 2.0,
                "weight=thin|normal|bold parsed accurately");
            Check(optCompact.BondLength == 48.0 && optSizeNormal.BondLength == null && optHd.BondLength == 120.0,
                "size=compact|normal|hd parsed accurately");
            var compactPng = MoleculeRenderer.Render("c1ccccc1", optCompact);
            var defaultPng = MoleculeRenderer.Render("c1ccccc1", RenderOptions.Parse("bg=white"));
            var hdPng = MoleculeRenderer.Render("c1ccccc1", optHd);
            AssertValidPng(MoleculeRenderer.Render("c1ccccc1", optThin), "ThinBenzene");
            AssertValidPng(MoleculeRenderer.Render("c1ccccc1", optBold), "BoldBenzene");
            int compactW = (compactPng[16] << 24) | (compactPng[17] << 16) | (compactPng[18] << 8) | compactPng[19];
            int defaultW = (defaultPng[16] << 24) | (defaultPng[17] << 16) | (defaultPng[18] << 8) | defaultPng[19];
            int hdW = (hdPng[16] << 24) | (hdPng[17] << 16) | (hdPng[18] << 8) | hdPng[19];
            Check(compactW < defaultW && defaultW < hdW, $"Resolution scaling monotonic: compact({compactW}) < default({defaultW}) < hd({hdW})");
            cases += 4;

            // 8E. Quick Preset ExcelFormulaRewriter replaces preset/visual keys (weight/bg/theme/carbon/spacing/margin) and preserves size=, hl-color=, align=, rot=, label=, and 3rd arg [highlight]
            var rwStatus = Smiles2Img.Excel.Formulas.ExcelFormulaRewriter.TryRewriteImageStyle(
                "=SMILES2IMG(A2, \"bg=white theme=color weight=bold size=hd hl-color=#2563EB align=c1ccccc1 rot=30 label=stereo\", \"c1ccccc1\")",
                "preset=acs", out var rwFormula);
            Check(rwStatus == Smiles2Img.Excel.Formulas.FormulaRewriteStatus.Updated &&
                  rwFormula == "=SMILES2IMG(A2, \"preset=acs size=hd hl-color=#2563EB align=c1ccccc1 rot=30 label=stereo\", \"c1ccccc1\")",
                $"ExcelFormulaRewriter replaces preset visual keys and preserves size/hl-color/align/rot/label/3rd arg: {rwFormula}");
            cases++;

            // 8F. Strict validation & DiagnosticLog: bad style fails TryParse; bad highlight/align SMARTS throws InvalidSmilesException (#VALUE!) + logs
            var sinkLines = new List<string>();
            DiagnosticLog.Clear();
            var prevSink = DiagnosticLog.ExternalSink;
            try
            {
                DiagnosticLog.ExternalSink = line => { lock (sinkLines) sinkLines.Add(line); };
                Check(!Functions.TryParseOptions("SMILES2IMG", "bww unknown_token", null, out _, out var badStyleErr) &&
                      Equals(badStyleErr, ExcelError.ExcelErrorValue),
                    "Invalid style triggers #VALUE! and logs DiagnosticLog warning");

                bool hlThrew = false;
                try { _ = MoleculeRenderer.Render("c1ccccc1", RenderOptions.Parse("bg=white", "[[[bad")); }
                catch (InvalidSmilesException) { hlThrew = true; }
                Check(hlThrew, "Invalid [highlight] SMARTS throws InvalidSmilesException (#VALUE!)");

                bool alnThrew = false;
                try { _ = MoleculeRenderer.Render("c1ccccc1", RenderOptions.Parse("bg=white align=[[[bad")); }
                catch (InvalidSmilesException) { alnThrew = true; }
                Check(alnThrew, "Invalid align= SMARTS throws InvalidSmilesException (#VALUE!)");

                var recent = DiagnosticLog.GetRecentEntries();
                Check(recent.Any(l => l.Contains("[SMILES2IMG]") && l.Contains("bww")), "DiagnosticLog records unrecognized style token");
                Check(recent.Any(l => l.Contains("[Highlight]") && l.Contains("[[[bad")), "DiagnosticLog records invalid highlight query");
                Check(recent.Any(l => l.Contains("[Align]") && l.Contains("[[[bad")), "DiagnosticLog records invalid align= scaffold");
                Check(sinkLines.Count >= 3, $"ExternalSink received {sinkLines.Count} diagnostic entries");
            }
            finally
            {
                DiagnosticLog.ExternalSink = prevSink;
            }
            cases += 4;
        }

        PassStrictUnitSuite("Strict Unit 1: Excel 2D Rendering, Reactions, Options & Guardrails", cases, 300);
    }

    private static void AssertValidPng(byte[]? bytes, string label)
    {
        Check(bytes != null && bytes.Length > 150, $"{label}: PNG length > 150 B");
        Check(bytes![0] == 0x89 && bytes[1] == 0x50 && bytes[2] == 0x4E && bytes[3] == 0x47,
            $"{label}: valid PNG signature");
        int w = (bytes[16] << 24) | (bytes[17] << 16) | (bytes[18] << 8) | bytes[19];
        int h = (bytes[20] << 24) | (bytes[21] << 16) | (bytes[22] << 8) | bytes[23];
        Check(w >= 40 && h >= 40, $"{label}: PNG IHDR dimensions >= 40x40 (got {w}x{h})");
    }
}
