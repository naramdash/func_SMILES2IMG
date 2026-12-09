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
            ("Reaction B&W ACS", "CC(=O)O.OCC>>CC(=O)OCC.O", RenderOptions.Parse("trans", "bw", null)),
            ("Reaction White BG", "CC(=O)O.OCC>>CC(=O)OCC.O", RenderOptions.Parse("white", "color", null)),
            ("Reaction Dark Mode", "CC(=O)O.OCC>[H+]>CC(=O)OCC.O", RenderOptions.Parse("#0F172A", "white", null)),
            ("Reaction Custom Ink", "Oc1ccccc1C(=O)O.CC(=O)OC(=O)C>>CC(=O)Oc1ccccc1C(=O)O", RenderOptions.Parse("white", "ink=#1E40AF", null)),
            ("Reaction with highlight", "Oc1ccccc1C(=O)O.CC(=O)OC(=O)C>>CC(=O)Oc1ccccc1C(=O)O", RenderOptions.Parse("trans", "hl:c1ccccc1", null)),
            ("Reaction unfold H", "CCO>>CC=O", RenderOptions.Parse("trans", "h", null)),
            ("Reaction all-C", "CCO>>CC=O", RenderOptions.Parse("trans", "all-c", null)),
            ("Reaction atom numbers", "CC(=O)O.OCC>>CC(=O)OCC.O", RenderOptions.Parse("trans", "num", null)),
            ("Reaction stereo labels", "C[C@H](O)C(=O)O>>C[C@H](O)C(=O)OC", RenderOptions.Parse("trans", "stereo", null)),
            ("Reaction custom hex bg", "CC(=O)O.OCC>>CC(=O)OCC.O", RenderOptions.Parse("#FEF3C7", "bw", null)),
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

        // 5. RenderOptions.Parse & ColorHelper exhaustive matrix (100+ cases)
        string[] transparentAliases = ["", " ", "trans", "TRANS", "transparent", "none", "clear", "nobg", "bg=trans", "bg=transparent", "bg=none"];
        foreach (var alias in transparentAliases)
        {
            var opt = RenderOptions.Parse(alias, null, null);
            Check(opt.Background == "transparent", $"BG alias '{alias}' -> transparent, got '{opt.Background}'");
            Check(!ColorHelper.TryGetRgb(alias, out _, out _, out _), $"ColorHelper.TryGetRgb('{alias}') should be false (transparent)");
            cases++;
        }

        (string Input, string ExpectedNorm, double R, double G, double B)[] validColors =
        [
            ("white", "white", 1.0, 1.0, 1.0),
            ("WHITE", "white", 1.0, 1.0, 1.0),
            ("light", "light", 1.0, 1.0, 1.0),
            ("black", "black", 0.0, 0.0, 0.0),
            ("#FF0000", "#ff0000", 1.0, 0.0, 0.0),
            ("00FF00", "#00ff00", 0.0, 1.0, 0.0),
            ("#0000FF", "#0000ff", 0.0, 0.0, 1.0),
            ("#F0A", "#f0a", 1.0, 0.0, 170.0 / 255.0),
            ("bg=#1E293B", "#1e293b", 30.0 / 255.0, 41.0 / 255.0, 59.0 / 255.0),
            ("ink=#1E40AF", "#1e40af", 30.0 / 255.0, 64.0 / 255.0, 175.0 / 255.0),
            ("line=#DC2626", "#dc2626", 220.0 / 255.0, 38.0 / 255.0, 38.0 / 255.0),
            ("base=#0F766E", "#0f766e", 15.0 / 255.0, 118.0 / 255.0, 110.0 / 255.0),
            ("aliceblue", "aliceblue", 240.0 / 255.0, 248.0 / 255.0, 1.0),
            ("navy", "navy", 0.0, 0.0, 128.0 / 255.0),
            ("gold", "gold", 1.0, 215.0 / 255.0, 0.0),
            ("teal", "teal", 0.0, 128.0 / 255.0, 128.0 / 255.0)
        ];
        foreach (var (inp, norm, er, eg, eb) in validColors)
        {
            Check(ColorHelper.Normalize(inp) == norm, $"ColorHelper.Normalize('{inp}') == '{norm}'");
            Check(ColorHelper.TryGetRgb(inp, out var r, out var g, out var b), $"ColorHelper.TryGetRgb('{inp}') succeeded");
            Check(Math.Abs(r - er) < 0.01 && Math.Abs(g - eg) < 0.01 && Math.Abs(b - eb) < 0.01,
                $"ColorHelper RGB '{inp}': expected ({er:F2},{eg:F2},{eb:F2}), got ({r:F2},{g:F2},{b:F2})");
            cases++;
        }

        // Style & transform parsing cases
        (object? Bg, object? Style, object? Transform, bool Color, bool Num, bool Stereo, bool H, bool AllC, string? BaseColor, string? Hl, string? ExpectedTr)[] optionMatrix =
        [
            (null, null, null, true, false, false, false, false, null, null, null),
            (ExcelMissing.Value, ExcelEmpty.Value, ExcelMissing.Value, true, false, false, false, false, null, null, null),
            ("bw", null, null, false, false, false, false, false, null, null, null),
            (false, null, null, false, false, false, false, false, null, null, null),
            (0.0, null, null, false, false, false, false, false, null, null, null),
            (true, null, null, true, false, false, false, false, null, null, null),
            ("trans", "bw", null, false, false, false, false, false, null, null, null),
            ("trans", "mono", null, false, false, false, false, false, null, null, null),
            ("trans", "monochrome", null, false, false, false, false, false, null, null, null),
            ("trans", "black", null, false, false, false, false, false, null, null, null),
            ("trans", "grayscale", null, false, false, false, false, false, null, null, null),
            ("trans", "color", null, true, false, false, false, false, null, null, null),
            ("trans", "cpk", null, true, false, false, false, false, null, null, null),
            ("#0F172A", "white", null, true, false, false, false, false, "white", null, null),
            ("#0F172A", "light", null, true, false, false, false, false, "white", null, null),
            ("#0F172A", "bw white", null, false, false, false, false, false, "white", null, null),
            ("white", "ink=#1E40AF", null, true, false, false, false, false, "#1e40af", null, null),
            ("white", "line=#16A34A", null, true, false, false, false, false, "#16a34a", null, null),
            ("white", "base=navy", null, true, false, false, false, false, "navy", null, null),
            ("trans", "num", null, true, true, false, false, false, null, null, null),
            ("trans", "idx", null, true, true, false, false, false, null, null, null),
            ("trans", "stereo", null, true, false, true, false, false, null, null, null),
            ("trans", "chiral", null, true, false, true, false, false, null, null, null),
            ("trans", "h", null, true, false, false, true, false, null, null, null),
            ("trans", "unfoldh", null, true, false, false, true, false, null, null, null),
            ("trans", "all-c", null, true, false, false, false, true, null, null, null),
            ("trans", "carbon", null, true, false, false, false, true, null, null, null),
            ("trans", "bw num stereo h all-c", "rot90", false, true, true, true, true, null, null, "rot90"),
            ("trans", "bw|num|stereo", "rot180", false, true, true, false, false, null, null, "rot180"),
            ("trans", "bw,num;h", "rot270", false, true, false, true, false, null, null, "rot270"),
            ("trans", "bw+num+stereo", null, false, true, true, false, false, null, null, null),
            ("trans", "hl:c1ccccc1", null, true, false, false, false, false, null, "c1ccccc1", null),
            ("trans", "bw hl:[CX3](=O)[OX2H1]", null, false, false, false, false, false, null, "[CX3](=O)[OX2H1]", null),
            ("trans", "highlight:C(=O)O", null, true, false, false, false, false, null, "C(=O)O", null),
            ("trans", "hl=[#7;a]", "rot90", true, false, false, false, false, null, "[#7;a]", "rot90"),
            ("trans", "rot90", null, true, false, false, false, false, null, null, "rot90"),
            ("trans", "rot180", null, true, false, false, false, false, null, null, "rot180"),
            ("trans", "rot270", null, true, false, false, false, false, null, null, "rot270"),
            ("trans", "flip", "flipy", true, false, false, false, false, null, null, null), // mirror flips ignored for stereo safety
            ("trans", "bw", "rot90", false, false, false, false, false, null, null, "rot90"),
            ("white", "color num hl:c1ccccc1", "rot270", true, true, false, false, false, null, "c1ccccc1", "rot270")
        ];

        foreach (var m in optionMatrix)
        {
            var opt = RenderOptions.Parse(m.Bg, m.Style, m.Transform);
            Check(opt.Color == m.Color, $"Opt.Color mismatch for ({m.Bg},{m.Style},{m.Transform})");
            Check(opt.AtomNumbers == m.Num, $"Opt.Num mismatch for ({m.Bg},{m.Style},{m.Transform})");
            Check(opt.StereoLabels == m.Stereo, $"Opt.Stereo mismatch for ({m.Bg},{m.Style},{m.Transform})");
            Check(opt.UnfoldHydrogens == m.H, $"Opt.H mismatch for ({m.Bg},{m.Style},{m.Transform})");
            Check(opt.AllCarbons == m.AllC, $"Opt.AllC mismatch for ({m.Bg},{m.Style},{m.Transform})");
            Check(opt.BaseColor == m.BaseColor, $"Opt.BaseColor mismatch: expected '{m.BaseColor}', got '{opt.BaseColor}'");
            Check(opt.HighlightQuery == m.Hl, $"Opt.Hl mismatch: expected '{m.Hl}', got '{opt.HighlightQuery}'");
            Check(opt.Transform == m.ExpectedTr, $"Opt.Transform mismatch: expected '{m.ExpectedTr}', got '{opt.Transform}'");
            cases++;
        }

        // Render key style permutations on Aspirin & Ibuprofen (20 cases)
        string[] styleShowcase = ["color", "bw", "white", "ink=#1E40AF", "num", "stereo", "h", "all-c", "bw stereo", "bw num h", "hl:c1ccccc1", "bw hl:C(=O)O"];
        foreach (var st in styleShowcase)
        {
            var opt = RenderOptions.Parse(st == "white" ? "#0F172A" : "white", st, null);
            AssertValidPng(MoleculeRenderer.Render("CC(=O)Oc1ccccc1C(=O)O", opt), $"StyleRender:{st}");
            cases++;
        }
        foreach (var rot in new[] { "rot90", "rot180", "rot270" })
        {
            var opt = RenderOptions.Parse("trans", "stereo", rot);
            AssertValidPng(MoleculeRenderer.Render("CC(C)Cc1ccc([C@@H](C)C(=O)O)cc1", opt), $"RotRender:{rot}");
            cases++;
        }

        // 6. Pixel-level verification (transparent vs opaque white vs dark background vs highlighted ink)
        {
            var transPng = MoleculeRenderer.Render("c1ccccc1", RenderOptions.Parse("trans", "color", null));
            using (var ms = new MemoryStream(transPng))
            using (var bmp = new Bitmap(ms))
                Check(bmp.GetPixel(0, 0).A == 0, "Transparent BG corner pixel must have Alpha == 0");
            cases++;

            var whitePng = MoleculeRenderer.Render("c1ccccc1", RenderOptions.Parse("white", "color", null));
            using (var ms = new MemoryStream(whitePng))
            using (var bmp = new Bitmap(ms))
            {
                var px = bmp.GetPixel(0, 0);
                Check(px.A == 255 && px.R == 255 && px.G == 255 && px.B == 255, "White BG corner pixel must be opaque white");
            }
            cases++;

            var darkPng = MoleculeRenderer.Render("c1ccccc1", RenderOptions.Parse("#0F172A", "white", null));
            using (var ms = new MemoryStream(darkPng))
            using (var bmp = new Bitmap(ms))
            {
                var px = bmp.GetPixel(0, 0);
                Check(px.A == 255 && px.R == 15 && px.G == 23 && px.B == 42, "Dark BG corner pixel must match #0F172A");
            }
            cases++;

            var plainAspirin = MoleculeRenderer.Render("CC(=O)Oc1ccccc1C(=O)O", RenderOptions.Parse("white", "bw", null));
            var hlAspirin = MoleculeRenderer.Render("CC(=O)Oc1ccccc1C(=O)O", RenderOptions.Parse("white", "bw hl:c1ccccc1", null));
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

        // 8. Phase 3 Feature Upgrades: SAR align:<SMARTS>, multi-query & custom-color hl:, arbitrary rot<deg>, thin/bold/hd/compact
        {
            // 8A. Multi-query highlight + custom highlight color
            var optMultiHl = RenderOptions.Parse("white", "bw hl:c1ccccc1 hl:C(=O)O", null);
            Check(optMultiHl.HighlightQueries.Count == 2 &&
                  optMultiHl.HighlightQueries[0] == "c1ccccc1" &&
                  optMultiHl.HighlightQueries[1] == "C(=O)O",
                "Multi-query hl: parses both queries cleanly");
            var singleHlPng = MoleculeRenderer.Render("CC(=O)Oc1ccccc1C(=O)O", RenderOptions.Parse("white", "bw hl:c1ccccc1", null));
            var multiHlPng = MoleculeRenderer.Render("CC(=O)Oc1ccccc1C(=O)O", optMultiHl);
            AssertValidPng(multiHlPng, "MultiHlAspirin");
            Check(!singleHlPng.SequenceEqual(multiHlPng), "Multi-query highlight PNG differs from single-query highlight PNG");
            cases += 2;

            var optBlueHl = RenderOptions.Parse("white", "bw hl(#2563EB):c1ccccc1", null);
            Check(optBlueHl.HighlightColor == "#2563eb" && optBlueHl.HighlightQuery == "c1ccccc1",
                $"hl(#2563EB):c1ccccc1 parsed color='{optBlueHl.HighlightColor}', query='{optBlueHl.HighlightQuery}'");
            var blueHlPng = MoleculeRenderer.Render("CC(=O)Oc1ccccc1C(=O)O", optBlueHl);
            AssertValidPng(blueHlPng, "BlueHlAspirin");
            Check(!singleHlPng.SequenceEqual(blueHlPng), "Custom blue highlight color PNG differs from default red highlight");

            var optNamedHl = RenderOptions.Parse("white", "bw hl:c1ccccc1 hl-color=green", null);
            Check(optNamedHl.HighlightColor == "green", $"hl-color=green parsed: '{optNamedHl.HighlightColor}'");
            AssertValidPng(MoleculeRenderer.Render("CC(=O)Oc1ccccc1C(=O)O", optNamedHl), "GreenHlAspirin");
            cases += 2;

            // 8B. SAR scaffold alignment (align:<SMARTS> in both style and transform args, plus unmatched no-op & stereo preservation)
            var optAlignStyle = RenderOptions.Parse("white", "stereo align:c1ccccc1C(=O)O", null);
            Check(optAlignStyle.AlignScaffold == "c1ccccc1C(=O)O", $"AlignScaffold in style: '{optAlignStyle.AlignScaffold}'");
            var optAlignTransform = RenderOptions.Parse("white", "stereo", "align:c1ccccc1C(=O)O");
            Check(optAlignTransform.AlignScaffold == "c1ccccc1C(=O)O", $"AlignScaffold in transform: '{optAlignTransform.AlignScaffold}'");
            var alignedAspirin = MoleculeRenderer.Render("CC(=O)Oc1ccccc1C(=O)O", optAlignStyle);
            var alignedIbuprofen = MoleculeRenderer.Render("CC(C)Cc1ccc([C@@H](C)C(=O)O)cc1", RenderOptions.Parse("white", "stereo", "align:c1ccccc1"));
            var unmatchedAligned = MoleculeRenderer.Render("CCO", optAlignStyle);
            AssertValidPng(alignedAspirin, "AlignedAspirin");
            AssertValidPng(alignedIbuprofen, "AlignedIbuprofen");
            AssertValidPng(unmatchedAligned, "UnmatchedAlignFallback");
            Check(optAlignStyle.ToKeyString().Contains("ALN-"), $"ToKeyString includes ALN hash: {optAlignStyle.ToKeyString()}");
            cases += 4;

            // 8C. Arbitrary planar rotation (rot30, rot-45, rot135, rot45.5) + exact composition (rot30 + rot60 == rot90)
            foreach (var deg in new[] { "rot30", "rot-45", "rot135", "rot45.5" })
            {
                var rotOpt = RenderOptions.Parse("white", "stereo", deg);
                Check(rotOpt.Transform == deg, $"Arbitrary rotation parsed: expected '{deg}', got '{rotOpt.Transform}'");
                AssertValidPng(MoleculeRenderer.Render("CC(C)Cc1ccc([C@@H](C)C(=O)O)cc1", rotOpt), $"ArbRot:{deg}");
                cases++;
            }
            var rot30And60Png = MoleculeRenderer.Render("CC(=O)Oc1ccccc1C(=O)O", RenderOptions.Parse("white", "bw", "rot30 rot60"));
            var rot90Png = MoleculeRenderer.Render("CC(=O)Oc1ccccc1C(=O)O", RenderOptions.Parse("white", "bw", "rot90"));
            Check(rot30And60Png.SequenceEqual(rot90Png), "Combined rot30+rot60 matches exact rot90 fast path byte-for-byte");
            cases++;

            // 8D. Line thickness & resolution presets (thin, bold, hd/dpi=300, compact)
            var optThin = RenderOptions.Parse("white", "thin", null);
            var optBold = RenderOptions.Parse("white", "bold", null);
            var optHd = RenderOptions.Parse("white", "hd", null);
            var optDpi300 = RenderOptions.Parse("white", "dpi=300", null);
            var optCompact = RenderOptions.Parse("white", "compact", null);
            Check(optThin.RelativeThickness == 1.0 && optBold.RelativeThickness == 2.2, "thin/bold thicknesses parsed");
            Check(optHd.BondLength == 120.0 && optDpi300.BondLength == 120.0 && optCompact.BondLength == 48.0, "hd/dpi=300/compact bond lengths parsed");
            var compactPng = MoleculeRenderer.Render("c1ccccc1", optCompact);
            var defaultPng = MoleculeRenderer.Render("c1ccccc1", RenderOptions.Parse("white", "color", null));
            var hdPng = MoleculeRenderer.Render("c1ccccc1", optHd);
            AssertValidPng(MoleculeRenderer.Render("c1ccccc1", optThin), "ThinBenzene");
            AssertValidPng(MoleculeRenderer.Render("c1ccccc1", optBold), "BoldBenzene");
            int compactW = (compactPng[16] << 24) | (compactPng[17] << 16) | (compactPng[18] << 8) | compactPng[19];
            int defaultW = (defaultPng[16] << 24) | (defaultPng[17] << 16) | (defaultPng[18] << 8) | defaultPng[19];
            int hdW = (hdPng[16] << 24) | (hdPng[17] << 16) | (hdPng[18] << 8) | hdPng[19];
            Check(compactW < defaultW && defaultW < hdW, $"Resolution scaling monotonic: compact({compactW}) < default({defaultW}) < hd({hdW})");
            cases += 4;

            // 8E. Batch Style ExcelFormulaRewriter preserves Phase 3 tokens (bold, hd, hl(#2563EB):..., align:..., rot30)
            var rwStatus = Smiles2Img.Excel.Formulas.ExcelFormulaRewriter.TryRewriteImageStyle(
                "=SMILES2IMG(A2, \"white\", \"color bold hd hl(#2563EB):c1ccccc1 align:c1ccccc1\", \"rot30\")",
                "trans", "bw", out var rwFormula);
            Check(rwStatus == Smiles2Img.Excel.Formulas.FormulaRewriteStatus.Updated &&
                  rwFormula == "=SMILES2IMG(A2, \"trans\", \"bw bold hd hl(#2563EB):c1ccccc1 align:c1ccccc1\", \"rot30\")",
                $"ExcelFormulaRewriter preserves Phase 3 tokens: {rwFormula}");
            cases++;

            // 8F. DiagnosticLog ring buffer + ExternalSink receives invalid style/transform/hl:/align: warnings without throwing
            var sinkLines = new List<string>();
            DiagnosticLog.Clear();
            var prevSink = DiagnosticLog.ExternalSink;
            try
            {
                DiagnosticLog.ExternalSink = line => { lock (sinkLines) sinkLines.Add(line); };
                _ = RenderOptions.Parse("white", "bww unknown_token", "badrot");
                AssertValidPng(MoleculeRenderer.Render("c1ccccc1", RenderOptions.Parse("white", "hl:[[[bad", "align:[[[bad")), "InvalidHlAlignSafeFallback");
                var recent = DiagnosticLog.GetRecentEntries();
                Check(recent.Any(l => l.Contains("[RenderOptions]") && l.Contains("bww")), "DiagnosticLog records unrecognized style token");
                Check(recent.Any(l => l.Contains("[RenderOptions]") && l.Contains("badrot")), "DiagnosticLog records unrecognized transform token");
                Check(recent.Any(l => l.Contains("[Highlight]") && l.Contains("[[[bad")), "DiagnosticLog records invalid hl: query");
                Check(recent.Any(l => l.Contains("[Align]") && l.Contains("[[[bad")), "DiagnosticLog records invalid align: scaffold");
                Check(sinkLines.Count >= 4, $"ExternalSink received {sinkLines.Count} diagnostic entries");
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
