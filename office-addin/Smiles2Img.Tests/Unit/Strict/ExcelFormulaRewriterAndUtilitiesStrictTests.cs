using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using ExcelDna.Integration;
using Smiles2Img;
using static Smiles2Img.Tests.TestAssert;
using Smiles2Img.Rendering;
using Smiles2Img.Network;
using Smiles2Img.Editors;
using Smiles2Img.Excel.Formulas;
using Smiles2Img.Excel.Images;
using Smiles2Img.Excel.Editors;

namespace Smiles2Img.Tests.Unit.Strict;

/// <summary>
/// Functional Unit 6: Excel Formula Rewriter (Lossless Batch Style across all 6 image UDFs),
/// FloatingPictures Geometry/Title/Aspect Helpers, CellImages.Key Determinism,
/// and All 33 Excel-DNA [ExcelFunction] Registration &amp; Tooltip Contracts.
/// </summary>
internal static class ExcelFormulaRewriterAndUtilitiesStrictTests
{
    public static void RunAll()
    {
        int cases = 0;

        string[] imageFuncs =
        [
            "SMILES2IMG", "NAME2IMG", "INCHI2IMG",
            "SMILES2IMG.FLOAT", "NAME2IMG.FLOAT", "INCHI2IMG.FLOAT"
        ];
        string[] presets =
        [
            "",
            "theme=bw",
            "bg=white",
            "theme=dark"
        ];

        // 1. All 6 image UDFs x 4 Batch Style presets x 5 arg shapes = 120 strict cases
        foreach (var fn in imageFuncs)
        {
            foreach (var st in presets)
            {
                var exp1 = string.IsNullOrEmpty(st) ? $"={fn}(A2)" : $"={fn}(A2, \"{st}\")";
                var exp2 = string.IsNullOrEmpty(st) ? $"={fn}(A2)" : $"={fn}(A2, \"{st}\")";
                var exp3 = string.IsNullOrEmpty(st)
                    ? $"={fn}(A2, \"label=num,stereo\", \"c1ccccc1\")"
                    : $"={fn}(A2, \"{st} label=num,stereo\", \"c1ccccc1\")";
                var exp4 = string.IsNullOrEmpty(st)
                    ? $"={fn}(A2, \"label=h,all-c rot=90\")"
                    : $"={fn}(A2, \"{st} label=h,all-c rot=90\")";
                var exp5 = string.IsNullOrEmpty(st)
                    ? $"={fn}(A2, , $B$3)"
                    : $"={fn}(A2, \"{st}\", $B$3)";

                // 1-arg
                var s1 = ExcelFormulaRewriter.TryRewriteImageStyle($"={fn}(A2)", st, out var r1);
                Check(s1 == FormulaRewriteStatus.Updated && r1 == exp1, $"1-arg {fn} -> '{st}': expected '{exp1}', got '{r1}'");
                cases++;

                // 2-arg theme-only
                var s2 = ExcelFormulaRewriter.TryRewriteImageStyle($"={fn}(A2, \"theme=bw\")", st, out var r2);
                Check(s2 == FormulaRewriteStatus.Updated && r2 == exp2, $"2-arg {fn} -> '{st}': expected '{exp2}', got '{r2}'");
                cases++;

                // 3-arg with structural tokens & highlight preserved
                var s3 = ExcelFormulaRewriter.TryRewriteImageStyle($"={fn}(A2, \"bg=white theme=bw label=num,stereo\", \"c1ccccc1\")", st, out var r3);
                Check(s3 == FormulaRewriteStatus.Updated && r3 == exp3, $"3-arg {fn} -> '{st}': expected '{exp3}', got '{r3}'");
                cases++;

                // 2-arg with rot= preserved
                var s4 = ExcelFormulaRewriter.TryRewriteImageStyle($"={fn}(A2, \"bg=#0F172A theme=dark label=h,all-c rot=90\")", st, out var r4);
                Check(s4 == FormulaRewriteStatus.Updated && r4 == exp4, $"rot {fn} -> '{st}': expected '{exp4}', got '{r4}'");
                cases++;

                // 3-arg with blank 2nd arg & cell-ref highlight
                var s5 = ExcelFormulaRewriter.TryRewriteImageStyle($"={fn}(A2, , $B$3)", st, out var r5);
                Check(s5 == FormulaRewriteStatus.Updated && r5 == exp5, $"hl-only {fn} -> '{st}': expected '{exp5}', got '{r5}'");
                cases++;
            }
        }

        // 2. Prefix preservation (@, _xll., @_xll., mixed-case) & idempotency across repeated Batch Styles (40 cases)
        string[] prefixes = ["@", "_xll.", "@_xll.", "  ", "@_XLL."];
        foreach (var pfx in prefixes)
        {
            foreach (var fn in new[] { "SMILES2IMG", "smiles2img.float", "Name2Img", "INCHI2IMG" })
            {
                var input = $"={pfx}{fn}(B5, \"bg=white ink=#1E40AF label=num rot=180\", \"c1ccccc1\")";
                var st1 = ExcelFormulaRewriter.TryRewriteImageStyle(input, "theme=bw", out var out1);
                Check(st1 == FormulaRewriteStatus.Updated, $"Prefix rewrite 1 failed: {input}");
                Check(out1.Contains("\"theme=bw label=num rot=180\"") && out1.Contains("\"c1ccccc1\"") && !out1.Contains("ink=#1E40AF") && !out1.Contains("bg=white"),
                    $"Prefix tokens preserved & old ink/bg stripped: {out1}");

                // Idempotency: applying the same preset again yields exact same output; switching preset replaces cleanly
                var st2 = ExcelFormulaRewriter.TryRewriteImageStyle(out1, "theme=bw", out var out2);
                Check(st2 == FormulaRewriteStatus.Updated && out2 == out1, $"Idempotency failed: '{out1}' vs '{out2}'");

                var st3 = ExcelFormulaRewriter.TryRewriteImageStyle(out2, "theme=dark", out var out3);
                Check(st3 == FormulaRewriteStatus.Updated && out3.Contains("\"theme=dark label=num rot=180\"") && !out3.Contains("theme=bw"),
                    $"Preset switch failed: {out3}");
                cases += 2;
            }
        }

        // 3. Dynamic style expressions ($D$1, cell ref, IF) & unwrapping prior batch prefixes without nesting bloat (24 cases)
        string[] dynamicStyleExprs =
        [
            "$D$1",
            "Sheet2!$C$1",
            "D2",
            "IF(E2>0, \"label=num\", \"\")",
            "TRIM(F2)",
            "\"label=num \" & $B$1"
        ];
        foreach (var dyn in dynamicStyleExprs)
        {
            var f0 = $"=SMILES2IMG(C5, {dyn}, $B$3)";
            Check(ExcelFormulaRewriter.TryRewriteImageStyle(f0, "theme=bw", out var f1) == FormulaRewriteStatus.Updated, $"Dyn1 {dyn}");
            Check(f1 == $"=SMILES2IMG(C5, \"theme=bw \" & ({dyn}), $B$3)", $"Dyn1 exact: {f1}");
            cases++;

            Check(ExcelFormulaRewriter.TryRewriteImageStyle(f1, "bg=white", out var f2) == FormulaRewriteStatus.Updated, $"Dyn2 {dyn}");
            Check(f2 == $"=SMILES2IMG(C5, \"bg=white \" & ({dyn}), $B$3)", $"Dyn2 unwrap no bloat: {f2}");
            cases++;

            Check(ExcelFormulaRewriter.TryRewriteImageStyle(f2, "theme=dark", out var f3) == FormulaRewriteStatus.Updated, $"Dyn3 {dyn}");
            Check(f3 == $"=SMILES2IMG(C5, \"theme=dark \" & ({dyn}), $B$3)", $"Dyn3 unwrap no bloat: {f3}");
            cases++;

            // Standard Color unwraps prefix back to original dynamic expression cleanly
            Check(ExcelFormulaRewriter.TryRewriteImageStyle(f3, "", out var f4) == FormulaRewriteStatus.Updated, $"Dyn4 default {dyn}");
            Check(f4 == $"=SMILES2IMG(C5, {dyn}, $B$3)", $"Dyn4 unwrapped exact: {f4}");
            cases++;
        }

        // 4. Quoted strings with commas/escaped quotes + nested 1st arguments (16 cases)
        string[] complexArg1s =
        [
            "\"{\"\"root\"\":{\"\"nodes\"\":[{\"\"$ref\"\":\"\"mol0\"\"}]}}\"",
            "TRIM(A2)",
            "INDEX('Compound Data'!$B$2:$B$100, MATCH(A2, 'Compound Data'!$A$2:$A$100, 0))",
            "SUBSTITUTE(A2, \" \", \"\")",
            "IF(A2=\"\", \"CCO\", A2)",
            "\"CC(=O)O.OCC>[H+]>CC(=O)OCC.O\"",
            "\"InChI=1S/C2H6O/c1-2-3/h3H,2H2,1H3\"",
            "Sheet1!A2"
        ];
        foreach (var a1 in complexArg1s)
        {
            var orig = $"=SMILES2IMG({a1}, \"bg=white theme=bw label=stereo rot=90\")";
            Check(ExcelFormulaRewriter.TryRewriteImageStyle(orig, "", out var rew) == FormulaRewriteStatus.Updated, $"Complex arg1: {a1}");
            Check(rew == $"=SMILES2IMG({a1}, \"label=stereo rot=90\")", $"Complex arg1 exact: {rew}");
            cases++;

            // Unquote round-trip check
            var quoted = ExcelFormulaRewriter.QuoteExcelString(a1);
            Check(ExcelFormulaRewriter.TryUnquoteExcelString(quoted, out var unq) && unq == a1, $"Quote/Unquote round-trip: {a1}");
            cases++;
        }

        // 5. Composite formulas -> SkippedComposite; non-image formulas & quoted sheet names -> NotApplicable (25 cases)
        string[] compositeFormulas =
        [
            "=IF(A2<>\"\", SMILES2IMG(A2), \"\")",
            "=IFERROR(SMILES2IMG(A2, \"theme=bw\"), \"\")",
            "=LET(s, A2, SMILES2IMG(s))",
            "=SWITCH(B2, 1, SMILES2IMG(A2), 2, NAME2IMG(A2))",
            "=IF(A2>0, SMILES2IMG(B2), INCHI2IMG(C2))",
            "=IF(A2>0, SMILES2IMG.FLOAT(B2), \"\")",
            "=IFNA(NAME2IMG(\"Aspirin\"), \"N/A\")",
            "=CHOOSE(1, SMILES2IMG(A2))"
        ];
        foreach (var comp in compositeFormulas)
        {
            var st = ExcelFormulaRewriter.TryRewriteImageStyle(comp, "theme=bw", out var unchanged);
            Check(st == FormulaRewriteStatus.SkippedComposite && unchanged == comp, $"SkippedComposite: {comp}");
            cases++;
        }

        string[] nonImageFormulas =
        [
            "", "   ", "Aspirin", "CCO",
            "=SUM(A1:A10)",
            "=SMILES2MW(A2)",
            "=SMILES2LOGP(A2)",
            "=SMILES2TPSA(A2, TRUE)",
            "=SMILES.MATCH(A2, \"c1ccccc1\")",
            "=INCHI2SMILES(A2)",
            "=KET2IMG(A2)",
            "=KET2FORMULA(A2)",
            "=NAME2SMILES(\"Aspirin\")",
            "=\"SMILES2IMG(A2)\"",
            "=IF(A2=\"SMILES2IMG(B2)\", 1, 0)",
            "='SMILES2IMG(1)'!A1",
            "=SUM('NAME2IMG(2)'!B2:B10)"
        ];
        foreach (var nonImg in nonImageFormulas)
        {
            var st = ExcelFormulaRewriter.TryRewriteImageStyle(nonImg, "theme=bw", out var unchanged);
            Check(st == FormulaRewriteStatus.NotApplicable && unchanged == nonImg,
                $"NotApplicable expected for '{nonImg}', got {st}");
            cases++;
        }

        // 6. FloatingPictures.Fit, TryParseTitle, Aspect & CellImages.Key determinism (50 cases)
        (double W, double H, double Aspect)[] fitCases =
        [
            (200, 100, 2.0), (200, 100, 1.0), (200, 100, 4.0), (100, 200, 0.5), (100, 200, 2.0),
            (60, 60, 1.5), (300, 80, 0.75), (80, 300, 3.0), (50, 25, 1.0), (400, 400, 1.33),
            (10, 10, 1.0), (500, 120, 2.5), (120, 500, 0.4), (75, 45, 1.6), (150, 90, 0.8)
        ];
        foreach (var (cw, ch, asp) in fitCases)
        {
            var (left, top, w, h) = FloatingPictures.Fit(10.0, 20.0, cw, ch, asp);
            Check(w > 0 && h > 0 && w <= cw + 0.01 && h <= ch + 0.01, $"Fit bounds ({cw}x{ch}, asp={asp})");
            Check(left >= 10.0 - 0.01 && top >= 20.0 - 0.01, $"Fit origin ({cw}x{ch})");
            Check(Math.Abs((w / h) - asp) < 0.05, $"Fit preserves aspect ratio {asp}: got {w / h:F3}");
            cases++;
        }

        // FloatingPictures.TryParseTitle valid & invalid
        foreach (var title in new[]
        {
            "SMILES2IMG.FLOAT|COLOR_BG-transparent_ABC123|1.5",
            "SMILES2IMG.FLOAT|BW_NUM_STR_BG-white_TR-rot90_DEADBEEF|0.75",
            "SMILES2IMG.FLOAT|KEY_1|2.25"
        })
        {
            Check(FloatingPictures.TryParseTitle(title, out var k, out var a) && !string.IsNullOrEmpty(k) && a > 0,
                $"TryParseTitle valid: {title}");
            cases++;
        }
        foreach (var badTitle in new[] { null, "", "Picture 1", "SMILES2IMG.FLOAT|", "SMILES2IMG.FLOAT|onlyone", "SMILES2IMG.FLOAT||1.5" })
        {
            Check(!FloatingPictures.TryParseTitle(badTitle, out _, out _), $"TryParseTitle invalid: '{badTitle}'");
            cases++;
        }
        // Owned titles with corrupted/non-positive/infinite aspect must gracefully fall back to aspect == 1.0
        foreach (var degradedTitle in new[] { "SMILES2IMG.FLOAT|k|notnum", "SMILES2IMG.FLOAT|k|0", "SMILES2IMG.FLOAT|k|-1", "SMILES2IMG.FLOAT|k|Infinity", "SMILES2IMG.FLOAT|k|NaN" })
        {
            Check(FloatingPictures.TryParseTitle(degradedTitle, out var dk, out var da) && dk == "k" && da == 1.0,
                $"TryParseTitle degraded aspect fallback: '{degradedTitle}' -> key='{dk}', aspect={da}");
            cases++;
        }

        // CellImages.Key determinism & distinctness across distinct styles/backgrounds/transforms
        var keySet = new HashSet<string>(StringComparer.Ordinal);
        string[] smSamples = ["CCO", "c1ccccc1", "CC(=O)Oc1ccccc1C(=O)O"];
        RenderOptions[] optSamples =
        [
            RenderOptions.Parse("bg=trans theme=color"),
            RenderOptions.Parse("bg=trans theme=bw"),
            RenderOptions.Parse("bg=white theme=color"),
            RenderOptions.Parse("bg=#0F172A theme=dark"),
            RenderOptions.Parse("label=num"),
            RenderOptions.Parse("label=stereo"),
            RenderOptions.Parse("label=h"),
            RenderOptions.Parse("label=all-c"),
            RenderOptions.Parse(null, "c1ccccc1"),
            RenderOptions.Parse("rot=90")
        ];
        foreach (var sm in smSamples)
        {
            foreach (var opt in optSamples)
            {
                var k1 = CellImages.Key(sm, opt);
                var k2 = CellImages.Key(sm, opt);
                Check(k1 == k2 && !string.IsNullOrWhiteSpace(k1), $"CellImages.Key deterministic ({sm})");
                Check(keySet.Add(k1), $"CellImages.Key collision detected: '{k1}'");
                cases++;
            }
        }

        // 7. All 33 Excel-DNA [ExcelFunction] registration, category, tooltip (<255 char), MacroType & argument contracts (34 cases)
        var allFunctions = typeof(Functions).GetMethods(BindingFlags.Public | BindingFlags.Static)
            .Concat(typeof(FloatFunctions).GetMethods(BindingFlags.Public | BindingFlags.Static))
            .Select(m => (Method: m, Attr: m.GetCustomAttribute<ExcelFunctionAttribute>()))
            .Where(x => x.Attr != null)
            .ToList();

        Check(allFunctions.Count == 33, $"Expected exact 33 registered Excel UDFs, found {allFunctions.Count}");
        Check(!allFunctions.Any(f => f.Attr!.Name!.StartsWith("KET", StringComparison.OrdinalIgnoreCase)),
            "No legacy KET2* or KET.MATCH Excel UDFs remain registered");
        cases++;

        var imgFnSet = new HashSet<string>(imageFuncs, StringComparer.OrdinalIgnoreCase);
        var seenNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var (method, attr) in allFunctions)
        {
            Check(!string.IsNullOrWhiteSpace(attr!.Name), $"UDF {method.Name} has Name");
            Check(seenNames.Add(attr.Name!), $"Duplicate ExcelFunction Name '{attr.Name}'");
            Check(attr.Category == "SMILES", $"UDF {attr.Name} Category == 'SMILES'");
            Check(!string.IsNullOrWhiteSpace(attr.Description) && attr.Description!.Length <= 255,
                $"UDF {attr.Name} Description length 1..255 (got {attr.Description?.Length})");
            bool expectedMacro = imgFnSet.Contains(attr.Name!);
            Check(attr.IsMacroType == expectedMacro, $"UDF {attr.Name} IsMacroType expected {expectedMacro}, got {attr.IsMacroType}");
            if (expectedMacro)
                Check(method.GetParameters().Length == 3, $"Image UDF {attr.Name} must have exact 3 parameters (input, style, highlight)");
            foreach (var p in method.GetParameters())
            {
                var pa = p.GetCustomAttribute<ExcelArgumentAttribute>();
                Check(pa != null && !string.IsNullOrWhiteSpace(pa.Name) && !string.IsNullOrWhiteSpace(pa.Description) && pa.Description!.Length <= 255,
                    $"UDF {attr.Name} param '{p.Name}' valid [ExcelArgument] <= 255 chars");
            }
            cases++;
        }

        // 8. Phase 0 safety regressions: Excel 255-char literal chunking, Mol* XML escaping & 16-thread Indigo/PubChem stress (24 cases)
        {
            var aspirinKet = MoleculeRenderer.TryConvertToKet("CC(=O)Oc1ccccc1C(=O)O")!;
            string[] literalSamples = ["CCO", "a\"b\"c", new string('C', 300), aspirinKet, aspirinKet + new string(' ', 400)];
            foreach (var sample in literalSamples)
            {
                Check(KetcherEditor.TryBuildFormulaStringExpression(sample, out var expr, showWarning: false),
                    $"FormulaStringExpression succeeded for len={sample.Length}");
                Check(KetcherEditor.ParseFormulaStringExpression(expr) == sample,
                    $"FormulaStringExpression exact round-trip for len={sample.Length}");
                // Verify every individual quoted chunk evaluates to <= 255 characters
                var chunks = System.Text.RegularExpressions.Regex.Matches(expr, @"""((?:""""|[^""])*)""");
                Check(chunks.Count >= 1, "At least 1 chunk produced");
                foreach (System.Text.RegularExpressions.Match m in chunks)
                {
                    var unescaped = m.Groups[1].Value.Replace("\"\"", "\"");
                    Check(unescaped.Length <= 255, $"Excel literal chunk length {unescaped.Length} must be <= 255");
                }
                cases++;
            }
            Check(!KetcherEditor.TryBuildFormulaStringExpression(new string('X', 8500), out _, showWarning: false),
                "Payload > 8000 chars rejected safely");
            cases++;

            // Mol* XML escaping with &, ", <, >, non-ASCII path
            var xml = MolstarSessionManager.BuildSessionXml("id&\"<>1", @"C:\Labs\A&B ""Protein"" <v2>\한글_1CRN.pdb", MolstarSessionManager.CompressGzip("{\"ok\":true}"));
            var parsedXml = System.Xml.Linq.XDocument.Parse(xml);
            Check(parsedXml.Root?.Attribute("id")?.Value == "id&\"<>1", "Molstar XML id escaped cleanly");
            Check(parsedXml.Root?.Attribute("pdb")?.Value == @"C:\Labs\A&B ""Protein"" <v2>\한글_1CRN.pdb", "Molstar XML pdb path escaped cleanly");
            cases += 2;

            // 16-thread concurrent Indigo render/highlight/info + PubChem offline stress
            string[] threadMols =
            [
                "CC(=O)Oc1ccccc1C(=O)O", "Cn1cnc2c1c(=O)n(C)c(=O)n2C", "CC(=O)Nc1ccc(O)cc1",
                "CC(C)Cc1ccc([C@@H](C)C(=O)O)cc1", "COc1ccc2cc([C@H](C)C(=O)O)ccc2c1",
                "NCC(=O)O", "c1ccccc1", "CS(=O)C"
            ];
            var errors = new System.Collections.Concurrent.ConcurrentBag<Exception>();
            System.Threading.Tasks.Parallel.For(0, 16, i =>
            {
                try
                {
                    for (int k = 0; k < 4; k++)
                    {
                        var sm = threadMols[(i + k) % threadMols.Length];
                        var info = MoleculeRenderer.TryGetMoleculeInfo(sm, resolvePubChem: false);
                        if (info == null || info.MolecularWeight <= 0)
                            throw new Exception($"Thread {i}: invalid MoleculeInfo for {sm}");
                        var png = MoleculeRenderer.Render(sm, RenderOptions.Parse("theme=color", "c1ccccc1"));
                        if (png.Length < 100)
                            throw new Exception($"Thread {i}: invalid PNG for {sm}");
                        var name = PubChemResolver.ResolveNameToSmilesOffline("Aspirin");
                        if (string.IsNullOrEmpty(name))
                            throw new Exception($"Thread {i}: offline Aspirin failed");
                    }
                }
                catch (Exception ex) { errors.Add(ex); }
            });
            Check(errors.IsEmpty, $"16-thread Indigo/PubChem stress failed: {errors.FirstOrDefault()}");
            cases += 16;

            // Phase 2 NativeImageWorkbook OpenXML multi-image batch integrity (N = 1, 10, 50, 100)
            var pngA = MoleculeRenderer.Render("CCO", RenderOptions.Default);
            var pngB = MoleculeRenderer.Render("c1ccccc1", RenderOptions.Default);
            foreach (int n in new[] { 1, 10, 50, 100 })
            {
                var batch = Enumerable.Range(0, n).Select(idx => idx % 2 == 0 ? pngA : pngB).ToArray();
                var xlsxBytes = NativeImageWorkbook.BuildBatchWorkbookBytes(batch);
                using var ms = new System.IO.MemoryStream(xlsxBytes);
                using var zip = new System.IO.Compression.ZipArchive(ms, System.IO.Compression.ZipArchiveMode.Read);
                for (int k = 1; k <= n; k++)
                {
                    var imgEntry = zip.GetEntry($"xl/media/image{k}.png");
                    Check(imgEntry != null && imgEntry!.Length == batch[k - 1].Length, $"Batch N={n} image{k}.png size exact");
                }
                var sheetXml = System.Xml.Linq.XDocument.Load(zip.GetEntry("xl/worksheets/sheet1.xml")!.Open());
                var metaXml = System.Xml.Linq.XDocument.Load(zip.GetEntry("xl/metadata.xml")!.Open());
                var rvXml = System.Xml.Linq.XDocument.Load(zip.GetEntry("xl/richData/rdrichvalue.xml")!.Open());
                var relXml = System.Xml.Linq.XDocument.Load(zip.GetEntry("xl/richData/richValueRel.xml")!.Open());
                var relsXml = System.Xml.Linq.XDocument.Load(zip.GetEntry("xl/richData/_rels/richValueRel.xml.rels")!.Open());
                Check(sheetXml.Descendants().Count(e => e.Name.LocalName == "c") == n, $"Batch N={n} sheet1 cell count");
                if (n > 1)
                {
                    Check(rvXml.Descendants().Count(e => e.Name.LocalName == "rv") == n, $"Batch N={n} rdrichvalue count");
                    Check(relXml.Descendants().Count(e => e.Name.LocalName == "rel") == n, $"Batch N={n} richValueRel count");
                    Check(relsXml.Descendants().Count(e => e.Name.LocalName == "Relationship") == n, $"Batch N={n} rels count");
                    Check(metaXml.Descendants().Count(e => e.Name.LocalName == "rc") == n, $"Batch N={n} metadata valueMetadata count");
                }
                cases += 2;
            }
        }

        PassStrictUnitSuite("Strict Unit 6: Excel FormulaRewriter, Geometry/Cache Helpers & 33 UDF Contracts", cases, 300);
    }
}
