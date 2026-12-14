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
using Smiles2Img.Office;
using Smiles2Img.Excel.Formulas;
using Smiles2Img.Excel.Images;
using Smiles2Img.Excel.Editors;

namespace Smiles2Img.Tests.Unit.Strict;

/// <summary>
/// Functional Unit 6: Excel Formula Rewriter (Lossless Batch Style across both SMILES image UDFs &amp; nested bridge calls),
/// FloatingPictures Geometry/Title/Aspect Helpers, CellImages.Key Determinism,
/// and All 22 Excel-DNA [ExcelFunction] Registration &amp; Tooltip Contracts.
/// </summary>
internal static class ExcelFormulaRewriterAndUtilitiesStrictTests
{
    public static void RunAll()
    {
        int cases = 0;

        string[] imageFuncs =
        [
            "SMILES2IMG",
            "SMILES2IMG.FLOAT"
        ];
        string[] arg1Variants =
        [
            "A2",
            "NAME2SMILES(A2)"
        ];
        string[] presets =
        [
            "",
            "preset=acs",
            "preset=patent",
            "preset=slide",
            "preset=dark-mono",
            "preset=dark"
        ];

        // 1. Both image UDFs x 2 arg1 forms (direct & NAME2SMILES bridge) x 6 Style Presets x 5 arg shapes = 120 strict cases
        foreach (var fn in imageFuncs)
        {
            foreach (var a1 in arg1Variants)
            {
                foreach (var st in presets)
                {
                    var exp1 = string.IsNullOrEmpty(st) ? $"={fn}({a1})" : $"={fn}({a1}, \"{st}\")";
                    var exp2 = string.IsNullOrEmpty(st) ? $"={fn}({a1})" : $"={fn}({a1}, \"{st}\")";
                    var exp3 = string.IsNullOrEmpty(st)
                        ? $"={fn}({a1}, \"label=num,stereo\", \"c1ccccc1\")"
                        : $"={fn}({a1}, \"{st} label=num,stereo\", \"c1ccccc1\")";
                    var exp4 = string.IsNullOrEmpty(st)
                        ? $"={fn}({a1}, \"label=h rot=90\")"
                        : $"={fn}({a1}, \"{st} label=h rot=90\")";
                    var exp5 = string.IsNullOrEmpty(st)
                        ? $"={fn}({a1}, , $B$3)"
                        : $"={fn}({a1}, \"{st}\", $B$3)";

                    // 1-arg
                    var s1 = ExcelFormulaRewriter.TryRewriteImageStyle($"={fn}({a1})", st, out var r1);
                    Check(s1 == FormulaRewriteStatus.Updated && r1 == exp1, $"1-arg {fn}({a1}) -> '{st}': expected '{exp1}', got '{r1}'");
                    cases++;

                    // 2-arg theme-only
                    var s2 = ExcelFormulaRewriter.TryRewriteImageStyle($"={fn}({a1}, \"preset=acs\")", st, out var r2);
                    Check(s2 == FormulaRewriteStatus.Updated && r2 == exp2, $"2-arg {fn}({a1}) -> '{st}': expected '{exp2}', got '{r2}'");
                    cases++;

                    // 3-arg with structural tokens & highlight preserved
                    var s3 = ExcelFormulaRewriter.TryRewriteImageStyle($"={fn}({a1}, \"bg=white theme=bw label=num,stereo\", \"c1ccccc1\")", st, out var r3);
                    Check(s3 == FormulaRewriteStatus.Updated && r3 == exp3, $"3-arg {fn}({a1}) -> '{st}': expected '{exp3}', got '{r3}'");
                    cases++;

                    // 2-arg with rot= preserved and preset-owned carbon= replaced cleanly
                    var s4 = ExcelFormulaRewriter.TryRewriteImageStyle($"={fn}({a1}, \"bg=#0F172A theme=dark carbon=all label=h rot=90\")", st, out var r4);
                    Check(s4 == FormulaRewriteStatus.Updated && r4 == exp4, $"rot {fn}({a1}) -> '{st}': expected '{exp4}', got '{r4}'");
                    cases++;

                    // 3-arg with blank 2nd arg & cell-ref highlight
                    var s5 = ExcelFormulaRewriter.TryRewriteImageStyle($"={fn}({a1}, , $B$3)", st, out var r5);
                    Check(s5 == FormulaRewriteStatus.Updated && r5 == exp5, $"hl-only {fn}({a1}) -> '{st}': expected '{exp5}', got '{r5}'");
                    cases++;
                }
            }
        }

        // 2. Prefix preservation (@, _xll., @_xll., mixed-case) & idempotency across repeated Batch Styles (40 cases)
        string[] prefixes = ["@", "_xll.", "@_xll.", "  ", "@_XLL."];
        foreach (var pfx in prefixes)
        {
            foreach (var fn in new[] { "SMILES2IMG", "smiles2img.float", "Smiles2Img", "SMILES2IMG.FLOAT" })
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

        // 3b. Style Editor single-cell highlight preservation when Arg 3 is a cell reference ($B$3)
        {
            const string dynHlFormula = "=SMILES2IMG(A2, \"theme=bw\", $B$3)";
            Check(ExcelFormulaRewriter.TryRewriteImageStyleAndHighlight(
                    dynHlFormula, "preset=acs", "c1ccccc1", preservePerCell: false, out var rKeep, preserveNonLiteralHighlight: true)
                == FormulaRewriteStatus.Updated, "DynHL keep status");
            Check(rKeep == "=SMILES2IMG(A2, \"preset=acs\", $B$3)",
                $"Unmodified cell-ref highlight must stay intact: got '{rKeep}'");
            cases++;

            Check(ExcelFormulaRewriter.TryRewriteImageStyleAndHighlight(
                    dynHlFormula, "preset=acs", "C(=O)O", preservePerCell: false, out var rOverwrite, preserveNonLiteralHighlight: false)
                == FormulaRewriteStatus.Updated, "DynHL explicit edit status");
            Check(rOverwrite == "=SMILES2IMG(A2, \"preset=acs\", \"C(=O)O\")",
                $"Explicitly edited highlight must overwrite Arg 3: got '{rOverwrite}'");
            cases++;

            Check(ExcelFormulaRewriter.TryRewriteImageStyleAndHighlight(
                    "=SMILES2IMG(A2, \"theme=bw\", \"c1ccccc1\")", "preset=acs", "", preservePerCell: false, out var rClearLit, preserveNonLiteralHighlight: false)
                == FormulaRewriteStatus.Updated, "Literal HL clear status");
            Check(rClearLit == "=SMILES2IMG(A2, \"preset=acs\")",
                $"Clearing literal Arg 3 drops trailing empty arg: got '{rClearLit}'");
            cases++;
        }

        // 3c. Generalized dynamic prefix unwrap (multi-token + parens inside align=), ContainsImageFormula,
        //     StyleBatchRenderer caching/merge modes, and lazy PasteStructure candidate resolution
        {
            const string dynStyleFormula = "=SMILES2IMG(A2, $D$1)";
            Check(ExcelFormulaRewriter.TryRewriteImageStyleAndHighlight(
                    dynStyleFormula, "preset=acs label=stereo align=CC(=O)O", null, preservePerCell: true, out var rDyn1)
                == FormulaRewriteStatus.Updated, "DynStyle multi-token wrap");
            Check(rDyn1 == "=SMILES2IMG(A2, \"preset=acs label=stereo align=CC(=O)O \" & ($D$1))",
                $"DynStyle multi-token wrap exact: got '{rDyn1}'");
            cases++;

            Check(ExcelFormulaRewriter.TryRewriteImageStyleAndHighlight(
                    rDyn1, "preset=dark weight=2", null, preservePerCell: true, out var rDyn2)
                == FormulaRewriteStatus.Updated, "DynStyle multi-token unwrap without nesting");
            Check(rDyn2 == "=SMILES2IMG(A2, \"preset=dark weight=2 \" & ($D$1))",
                $"DynStyle unwrap with inner parens exact: got '{rDyn2}'");
            cases++;

            Check(ExcelFormulaRewriter.TryRewriteImageStyleAndHighlight(
                    rDyn2, "", null, preservePerCell: true, out var rDyn3)
                == FormulaRewriteStatus.Updated, "DynStyle reset to original dynamic expr");
            Check(rDyn3 == "=SMILES2IMG(A2, $D$1)",
                $"DynStyle reset exact: got '{rDyn3}'");
            cases++;

            Check(ExcelFormulaRewriter.ContainsImageFormula("=SMILES2IMG(A1)"), "ContainsImageFormula standalone");
            Check(ExcelFormulaRewriter.ContainsImageFormula("=IF(A1<>\"\", SMILES2IMG.FLOAT(A1), \"\")"), "ContainsImageFormula composite");
            Check(ExcelFormulaRewriter.ContainsImageFormula("=_xll.SMILES2IMG(NAME2SMILES(A1))"), "ContainsImageFormula _xll prefix with NAME2SMILES bridge");
            Check(!ExcelFormulaRewriter.ContainsImageFormula("=_xll.NAME2IMG(A1)"), "ContainsImageFormula rejects removed NAME2IMG");
            Check(!ExcelFormulaRewriter.ContainsImageFormula("=\"SMILES2IMG(A1)\""), "ContainsImageFormula ignores string literal");
            Check(!ExcelFormulaRewriter.ContainsImageFormula("='SMILES2IMG'!A1"), "ContainsImageFormula ignores quoted sheet name");
            Check(!ExcelFormulaRewriter.ContainsImageFormula("=SUM(A1:A5)"), "ContainsImageFormula rejects non-image formula");
            cases += 7;

            // StyleBatchRenderer: explicit StyleMergeMode (QuickPreset / PreservePerItemGeometry / OverwriteAll) + cache identity
            var quickBatch = new StyleBatchRenderer("preset=acs", null, StyleMergeMode.QuickPreset);
            Check(quickBatch.TryRender("CC(=O)Oc1ccccc1C(=O)O", "theme=dark rot=90", "c1ccccc1", out var br1) && br1.PngBytes.Length > 100,
                "StyleBatchRenderer quick preset render #1");
            Check(br1.MinimalStyle == "preset=acs rot=90" && br1.EffectiveHighlight == "c1ccccc1",
                $"StyleBatchRenderer quick preset preserved rot/hl: style='{br1.MinimalStyle}', hl='{br1.EffectiveHighlight}'");
            Check(quickBatch.TryRender("CC(=O)Oc1ccccc1C(=O)O", "theme=bw rot=90", "c1ccccc1", out var br2) &&
                  ReferenceEquals(br1.PngBytes, br2.PngBytes),
                "StyleBatchRenderer reuses cached PNG bytes when effective style + highlight match");
            cases += 2;

            var preserveBatch = new StyleBatchRenderer("preset=dark label=stereo", "CCO", StyleMergeMode.PreservePerItemGeometry);
            Check(preserveBatch.TryRender("CC(C)Cc1ccc([C@H](C)C(=O)O)cc1", "rot=45 align=c1ccccc1", "c1ccccc1", out var br3),
                "StyleBatchRenderer preserve-per-item render");
            Check(br3.MinimalStyle.Contains("preset=dark") && br3.MinimalStyle.Contains("label=stereo") &&
                  br3.MinimalStyle.Contains("rot=45") && br3.MinimalStyle.Contains("align=c1ccccc1") &&
                  br3.EffectiveHighlight == "c1ccccc1",
                $"StyleBatchRenderer preserved per-item geometry & highlight: '{br3.MinimalStyle}', hl='{br3.EffectiveHighlight}'");
            cases++;

            var overwriteBatch = new StyleBatchRenderer("preset=patent", "C(=O)O", StyleMergeMode.OverwriteAll);
            Check(overwriteBatch.TryRender("CC(=O)Oc1ccccc1C(=O)O", "rot=90 align=c1ccccc1", "c1ccccc1", out var br4) &&
                  br4.MinimalStyle == "preset=patent" && br4.EffectiveHighlight == "C(=O)O",
                $"StyleBatchRenderer OverwriteAll replaces style & highlight verbatim: '{br4.MinimalStyle}', hl='{br4.EffectiveHighlight}'");
            cases++;

            // Lazy PasteStructure candidate resolution (tagged & tag-less overloads; no clipboard read when selection already matches)
            bool lazyProviderInvoked = false;
            var outcome1 = PasteStructureWorkflow.ResolveCandidates(
                [
                    new PasteStructureCandidate<string>("CCO", tag: "selection"),
                    new PasteStructureCandidate<string>(() => { lazyProviderInvoked = true; return "c1ccccc1"; }, tag: "clipboard")
                ],
                RenderOptions.Default,
                IntPtr.Zero,
                out var pasteRes1,
                out var matchedTag1);
            Check(outcome1 == PasteStructureOutcome.Resolved && pasteRes1 != null && pasteRes1.Smiles == "CCO" &&
                  matchedTag1 == "selection" && !lazyProviderInvoked,
                "PasteStructureWorkflow.ResolveCandidates resolves first valid candidate lazily without invoking fallback provider");
            cases++;

            var outcome2 = PasteStructureWorkflow.ResolveCandidates(
                [
                    new PasteStructureCandidate("   "),
                    new PasteStructureCandidate("12345"),
                    new PasteStructureCandidate(() => "c1ccccc1")
                ],
                RenderOptions.Default,
                IntPtr.Zero,
                out var pasteRes2);
            Check(outcome2 == PasteStructureOutcome.Resolved && pasteRes2 != null && !string.IsNullOrEmpty(pasteRes2.Smiles),
                "PasteStructureWorkflow.ResolveCandidates tag-less overload falls through invalid candidates to clipboard fallback");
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
            "INCHI2SMILES(A2)",
            "INCHI2SMILES(\"InChI=1S/C2H6O/c1-2-3/h3H,2H2,1H3\")",
            "NAME2SMILES(\"Aspirin\")",
            "CAS2SMILES(\"50-78-2\")",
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

        // 4b. Nested bridge call unwrapping & arg-1 replacement for =SMILES2IMG(INCHI2SMILES(A2), ...) / NAME2SMILES(...)
        {
            Check(ExcelFormulaRewriter.TryUnwrapNestedBridgeCall("INCHI2SMILES(A2)", out var bf1, out var bi1) &&
                  bf1 == "INCHI2SMILES" && bi1 == "A2", "Unwrap INCHI2SMILES(A2)");
            Check(ExcelFormulaRewriter.TryUnwrapNestedBridgeCall("_xll.INCHI2SMILES('Sheet 1'!B5)", out var bf2, out var bi2) &&
                  bf2 == "INCHI2SMILES" && bi2 == "'Sheet 1'!B5", "Unwrap _xll.INCHI2SMILES(sheet ref)");
            Check(ExcelFormulaRewriter.TryUnwrapNestedBridgeCall("NAME2SMILES(\"Aspirin\")", out var bf3, out var bi3) &&
                  bf3 == "NAME2SMILES" && bi3 == "\"Aspirin\"", "Unwrap NAME2SMILES literal");
            Check(ExcelFormulaRewriter.TryUnwrapNestedBridgeCall("CAS2SMILES(\"50-78-2\")", out var bf4, out var bi4) &&
                  bf4 == "CAS2SMILES" && bi4 == "\"50-78-2\"", "Unwrap CAS2SMILES literal");
            Check(ExcelFormulaRewriter.TryUnwrapNestedBridgeCall("_xll.CAS2SMILES(C5)", out var bf5, out var bi5) &&
                  bf5 == "CAS2SMILES" && bi5 == "C5", "Unwrap _xll.CAS2SMILES cell ref");
            Check(!ExcelFormulaRewriter.TryUnwrapNestedBridgeCall("A2", out _, out _), "Plain cell ref is not a nested bridge call");
            Check(!ExcelFormulaRewriter.TryUnwrapNestedBridgeCall("TRIM(A2)", out _, out _), "Unrelated Excel function is not unwrapped");
            Check(!ExcelFormulaRewriter.TryUnwrapNestedBridgeCall("INCHI2SMILES(A2, B2)", out _, out _), "Multi-arg call is rejected");

            Check(ExcelFormulaRewriter.TryRewriteImageFirstArgument(
                      "=SMILES2IMG(INCHI2SMILES(A2), \"theme=bw rot=90\", \"c1ccccc1\")", "\"CCO\"", out var rwArg1) &&
                  rwArg1 == "=SMILES2IMG(\"CCO\", \"theme=bw rot=90\", \"c1ccccc1\")",
                $"TryRewriteImageFirstArgument preserves style & highlight: got '{rwArg1}'");
            Check(ExcelFormulaRewriter.TryRewriteImageFirstArgument(
                      "=SMILES2IMG.FLOAT(NAME2SMILES(A2), \"preset=acs\")", "\"CCO\"", out var rwArg2, overrideFuncName: "SMILES2IMG") &&
                  rwArg2 == "=SMILES2IMG(\"CCO\", \"preset=acs\")",
                $"TryRewriteImageFirstArgument overrides funcName cleanly: got '{rwArg2}'");
            cases += 10;
        }

        // 4c. In-cell Ketcher edit planner & writer contracts (empty, literal, cell-ref, ="...", plain text,
        //     nested INCHI2SMILES/NAME2SMILES/CAS2SMILES bridges, CAS2*/SMILES2CAS/NAME2CAS/CAS2NAME & composite blocking)
        {
            static (bool Ok, string Expr) BuildExpr(string s)
                => ExcelStructureManager.TryBuildFormulaStringExpression(s, out var e, showWarning: false)
                    ? (true, e)
                    : (false, "");

            // String-literal expression & formula parsing
            Check(ExcelFormulaRewriter.TryParseExcelStringExpression("\"CCO\"", out var pe1) && pe1 == "CCO", "Parse quoted literal");
            Check(ExcelFormulaRewriter.TryParseExcelStringExpression("\"CC\" & \"O\"", out var pe2) && pe2 == "CCO", "Parse chunked literal");
            Check(ExcelFormulaRewriter.TryParseExcelStringExpression("\"a\"\"b\"", out var pe3) && pe3 == "a\"b", "Parse escaped quote literal");
            Check(ExcelFormulaRewriter.TryParseExcelStringExpression("\"\"", out var pe4) && pe4 == "", "Parse empty string literal");
            Check(!ExcelFormulaRewriter.TryParseExcelStringExpression("\"CCO\" & A2", out _), "Reject mixed string + cell ref");
            Check(!ExcelFormulaRewriter.TryParseExcelStringExpression("A2", out _), "Reject plain cell ref as string expr");
            Check(ExcelFormulaRewriter.TryParseStringLiteralFormula("=\"CCO\"", out var lf1) && lf1 == "CCO", "Parse =\"CCO\" formula");
            Check(ExcelFormulaRewriter.TryParseStringLiteralFormula("= \"CC\" & \"O\"", out var lf2) && lf2 == "CCO", "Parse chunked =\"...\"&\"...\" formula");
            Check(ExcelFormulaRewriter.TryParseStringLiteralFormula("=\"\"", out var lf3) && lf3 == "", "Parse =\"\" formula");
            Check(!ExcelFormulaRewriter.TryParseStringLiteralFormula("CCO", out _), "Plain text is not a string-literal formula");
            Check(!ExcelFormulaRewriter.TryParseStringLiteralFormula("=\"CCO\" & A2", out _), "Mixed concat is not a pure string-literal formula");
            Check(!ExcelFormulaRewriter.TryParseStringLiteralFormula("=SMILES2IMG(\"CCO\")", out _), "Image formula is not a string-literal formula");
            cases += 12;

            // Single cell reference validation
            foreach (var validRef in new[] { "A2", "$A$2", "$A2", "A$2", "XFD1048576", "Sheet1!A2", "'Sheet 1'!$B$12", "'Bob''s Sheet'!C5", "시트1!A2", "Data.2026!Z9" })
            {
                Check(ExcelFormulaRewriter.IsSingleCellReference(validRef), $"Expected valid single cell ref: '{validRef}'");
                cases++;
            }
            foreach (var invalidRef in new[] { "", "A2:B2", "A:A", "2:2", "XFE1", "A0", "A1048577", "'[Book1.xlsx]Sheet1'!A2", "A2 & \"O\"", "A2&\"O\"", "TRIM(A2)", "INCHI2SMILES(A2)", "CAS2SMILES(A2)", "NAME2SMILES(A2)", "\"CCO\"" })
            {
                Check(!ExcelFormulaRewriter.IsSingleCellReference(invalidRef), $"Expected rejected cell ref: '{invalidRef}'");
                cases++;
            }

            // Case 0: Empty cell -> InsertNewImageFormula (=SMILES2IMG / .FLOAT + auto resize)
            var emptyPlan = ExcelFormulaRewriter.PlanInCellEdit("", "");
            Check(emptyPlan.Mode == InCellEditMode.InsertNewImageFormula && emptyPlan.InitialInput == "", "Empty cell plan");
            Check(ExcelFormulaRewriter.TryBuildInCellEditWrite(emptyPlan, "", "CCCO", nativeImagesUnsupported: false, BuildExpr, out var emptyWrite365) &&
                  !emptyWrite365.WriteToReferencedCell && emptyWrite365.WriteFormula && emptyWrite365.AutoResizeCell &&
                  emptyWrite365.Content == "=SMILES2IMG(\"CCCO\")",
                $"Empty cell write (365): '{emptyWrite365.Content}'");
            Check(ExcelFormulaRewriter.TryBuildInCellEditWrite(emptyPlan, "", "CCCO", nativeImagesUnsupported: true, BuildExpr, out var emptyWriteLegacy) &&
                  emptyWriteLegacy.Content == "=SMILES2IMG.FLOAT(\"CCCO\")" && emptyWriteLegacy.AutoResizeCell,
                $"Empty cell write (legacy): '{emptyWriteLegacy.Content}'");
            cases += 3;

            // Case 3: =smiles2img("CCO"), styled/highlighted literal, chunked literal, and .FLOAT literal
            var litPlan = ExcelFormulaRewriter.PlanInCellEdit("=smiles2img(\"CCO\")", "");
            Check(litPlan.Mode == InCellEditMode.EditImageFormulaLiteral && litPlan.InitialInput == "CCO" && !litPlan.PreserveFloat, "Literal image formula plan");
            Check(ExcelFormulaRewriter.TryBuildInCellEditWrite(litPlan, "=smiles2img(\"CCO\")", "CCCO", false, BuildExpr, out var litWrite) &&
                  !litWrite.WriteToReferencedCell && litWrite.WriteFormula && !litWrite.AutoResizeCell &&
                  litWrite.Content == "=SMILES2IMG(\"CCCO\")",
                $"Literal image formula write: '{litWrite.Content}'");

            const string styledLitFormula = "=SMILES2IMG(\"CC\" & \"O\", \"theme=bw rot=90\", \"CO\")";
            var styledLitPlan = ExcelFormulaRewriter.PlanInCellEdit(styledLitFormula, "");
            Check(styledLitPlan.Mode == InCellEditMode.EditImageFormulaLiteral && styledLitPlan.InitialInput == "CCO", "Chunked styled literal plan");
            Check(ExcelFormulaRewriter.TryBuildInCellEditWrite(styledLitPlan, styledLitFormula, "CCCO", false, BuildExpr, out var styledLitWrite) &&
                  styledLitWrite.Content == "=SMILES2IMG(\"CCCO\", \"theme=bw rot=90\", \"CO\")",
                $"Styled literal write preserves style & highlight: '{styledLitWrite.Content}'");

            const string floatLitFormula = "=SMILES2IMG.FLOAT(\"CCO\", , $B$3)";
            var floatLitPlan = ExcelFormulaRewriter.PlanInCellEdit(floatLitFormula, "");
            Check(floatLitPlan.Mode == InCellEditMode.EditImageFormulaLiteral && floatLitPlan.PreserveFloat, "Float literal plan");
            Check(ExcelFormulaRewriter.TryBuildInCellEditWrite(floatLitPlan, floatLitFormula, "CCCO", false, BuildExpr, out var floatLitWrite) &&
                  floatLitWrite.Content == "=SMILES2IMG.FLOAT(\"CCCO\", , $B$3)",
                $"Float literal preserves .FLOAT & 3rd-arg ref: '{floatLitWrite.Content}'");
            cases += 6;

            // Case 4: ="CCO" and plain text "CCO" stay strings (never converted into =SMILES2IMG(...))
            var strFormulaPlan = ExcelFormulaRewriter.PlanInCellEdit("=\"CCO\"", "CCO");
            Check(strFormulaPlan.Mode == InCellEditMode.EditStringLiteralFormula && strFormulaPlan.InitialInput == "CCO", "=\"CCO\" plan");
            Check(ExcelFormulaRewriter.TryBuildInCellEditWrite(strFormulaPlan, "=\"CCO\"", "CCCO", false, BuildExpr, out var strFormulaWrite) &&
                  !strFormulaWrite.WriteToReferencedCell && strFormulaWrite.WriteFormula && !strFormulaWrite.AutoResizeCell &&
                  strFormulaWrite.Content == "=\"CCCO\"",
                $"=\"CCO\" write keeps string-literal formula: '{strFormulaWrite.Content}'");

            var longSmiles = new string('C', 260);
            Check(ExcelFormulaRewriter.TryBuildInCellEditWrite(strFormulaPlan, "=\"CCO\"", longSmiles, false, BuildExpr, out var longStrFormulaWrite) &&
                  longStrFormulaWrite.WriteFormula && longStrFormulaWrite.Content.StartsWith("=\"", StringComparison.Ordinal) &&
                  longStrFormulaWrite.Content.Contains("\"&\"") &&
                  ExcelFormulaRewriter.TryParseStringLiteralFormula(longStrFormulaWrite.Content, out var roundTrippedLong) &&
                  roundTrippedLong == longSmiles,
                "=\"...\" chunks >240-char SMILES cleanly while staying a pure string formula");

            var plainTextPlan = ExcelFormulaRewriter.PlanInCellEdit("CCO", "CCO");
            Check(plainTextPlan.Mode == InCellEditMode.EditPlainTextString && plainTextPlan.InitialInput == "CCO", "Plain text CCO plan");
            Check(ExcelFormulaRewriter.TryBuildInCellEditWrite(plainTextPlan, "CCO", "CCCO", false, BuildExpr, out var plainTextWrite) &&
                  !plainTextWrite.WriteToReferencedCell && !plainTextWrite.WriteFormula && !plainTextWrite.AutoResizeCell &&
                  plainTextWrite.Content == "CCCO",
                $"Plain text write stays plain text: '{plainTextWrite.Content}'");
            cases += 5;

            // Case 1: =smiles2img(A2) -> edits A2 when A2 is plain text, empty, or ="...", blocks when A2 is a calculated formula
            var refPlainPlan = ExcelFormulaRewriter.PlanInCellEdit(
                "=smiles2img(A2)", "",
                addr => new ReferencedCellSnapshot(true, false, addr, "CCO", "CCO"));
            Check(refPlainPlan.Mode == InCellEditMode.EditReferencedSourceCell &&
                  refPlainPlan.InitialInput == "CCO" &&
                  refPlainPlan.ReferencedWriteKind == ReferencedCellWriteKind.PlainText,
                "Cell-ref plain A2 plan");
            Check(ExcelFormulaRewriter.TryBuildInCellEditWrite(refPlainPlan, "=smiles2img(A2)", "CCCO", false, BuildExpr, out var refPlainWrite) &&
                  refPlainWrite.WriteToReferencedCell && !refPlainWrite.WriteFormula &&
                  refPlainWrite.Content == "CCCO" && refPlainWrite.UpdatedCallerFormula == "=SMILES2IMG(A2)",
                $"Cell-ref plain A2 write: content='{refPlainWrite.Content}', caller='{refPlainWrite.UpdatedCallerFormula}'");

            var refStyledPlan = ExcelFormulaRewriter.PlanInCellEdit(
                "=SMILES2IMG(A2, \"theme=bw\", \"CO\")", "",
                addr => new ReferencedCellSnapshot(true, false, addr, "=\"CCO\"", "CCO"));
            Check(refStyledPlan.Mode == InCellEditMode.EditReferencedSourceCell &&
                  refStyledPlan.InitialInput == "CCO" &&
                  refStyledPlan.ReferencedWriteKind == ReferencedCellWriteKind.StringLiteralFormula,
                "Cell-ref =\"CCO\" A2 plan");
            Check(ExcelFormulaRewriter.TryBuildInCellEditWrite(refStyledPlan, "=SMILES2IMG(A2, \"theme=bw\", \"CO\")", "CCCO", false, BuildExpr, out var refStrFormulaWrite) &&
                  refStrFormulaWrite.WriteToReferencedCell && refStrFormulaWrite.WriteFormula &&
                  refStrFormulaWrite.Content == "=\"CCCO\"" && refStrFormulaWrite.UpdatedCallerFormula == null,
                $"Cell-ref =\"CCO\" A2 preserves string formula & leaves caller intact: content='{refStrFormulaWrite.Content}', caller='{refStrFormulaWrite.UpdatedCallerFormula}'");

            var refLegacyPlan = ExcelFormulaRewriter.PlanInCellEdit(
                "=SMILES2IMG(A2)", "",
                addr => new ReferencedCellSnapshot(true, false, addr, "", ""));
            Check(ExcelFormulaRewriter.TryBuildInCellEditWrite(refLegacyPlan, "=SMILES2IMG(A2)", "CCCO", nativeImagesUnsupported: true, BuildExpr, out var refLegacyWrite) &&
                  refLegacyWrite.WriteToReferencedCell && refLegacyWrite.Content == "CCCO" &&
                  refLegacyWrite.UpdatedCallerFormula == "=SMILES2IMG.FLOAT(A2)",
                $"Cell-ref legacy upgrades caller to .FLOAT: '{refLegacyWrite.UpdatedCallerFormula}'");

            // Blocked referenced A2 formulas (including all CAS/Name/InChI conversions & general formulas)
            foreach (var upstreamFormula in new[]
            {
                "=CAS2SMILES(Z2)",
                "=NAME2SMILES(Z2)",
                "=INCHI2SMILES(Z2)",
                "=CAS2NAME(Z2)",
                "=NAME2CAS(Z2)",
                "=SMILES2CAS(Z2)",
                "=TRIM(Z2)",
                "=Z2 & \"O\""
            })
            {
                var blockedRefPlan = ExcelFormulaRewriter.PlanInCellEdit(
                    "=SMILES2IMG(A2)", "",
                    addr => new ReferencedCellSnapshot(true, false, addr, upstreamFormula, "CCO"));
                Check(blockedRefPlan.Mode == InCellEditMode.Blocked &&
                      !string.IsNullOrWhiteSpace(blockedRefPlan.BlockMessage) &&
                      blockedRefPlan.BlockMessage!.Contains("A2") &&
                      blockedRefPlan.BlockMessage!.Contains(upstreamFormula),
                    $"Referenced calculated cell '{upstreamFormula}' must be blocked with informative warning");
                cases++;
            }

            var selfRefPlan = ExcelFormulaRewriter.PlanInCellEdit(
                "=SMILES2IMG(B2)", "",
                addr => new ReferencedCellSnapshot(true, true, addr, "=SMILES2IMG(B2)", ""));
            Check(selfRefPlan.Mode == InCellEditMode.Blocked && selfRefPlan.BlockMessage!.Contains("circular"), "Self-reference blocked");
            var missingRefPlan = ExcelFormulaRewriter.PlanInCellEdit(
                "=SMILES2IMG(NoSheet!A2)", "",
                addr => new ReferencedCellSnapshot(false, false, addr, "", ""));
            Check(missingRefPlan.Mode == InCellEditMode.Blocked, "Unresolvable cell ref blocked");
            cases += 7;

            // Case 2: Blocked nested conversion bridges (INCHI2SMILES, NAME2SMILES, CAS2SMILES), composite formulas,
            //         and all non-image chemical/CAS/general formulas
            (string Formula, string ExpectedKeyword)[] blockedFormulaCases =
            [
                ("=smiles2img(inchi2smiles(A2))", "INCHI2SMILES"),
                ("=SMILES2IMG(INCHI2SMILES(\"InChI=1S/C2H6O/c1-2-3/h3H,2H2,1H3\"), \"theme=bw\")", "INCHI2SMILES"),
                ("=SMILES2IMG(NAME2SMILES(A2))", "NAME2SMILES"),
                ("=SMILES2IMG(CAS2SMILES(A2))", "CAS2SMILES"),
                ("=SMILES2IMG.FLOAT(CAS2SMILES(\"50-78-2\"), \"preset=acs\")", "CAS2SMILES"),
                ("=SMILES2IMG(TRIM(A2), \"theme=bw\")", "TRIM(A2)"),
                ("=SMILES2IMG(A2 & \"O\")", "A2 & \"O\""),
                ("=SMILES2IMG(A2:B2)", "A2:B2"),
                ("=IF(A2=\"\", \"\", SMILES2IMG(A2))", "wrapped"),
                ("=IFERROR(SMILES2IMG(\"CCO\"), \"\")", "wrapped"),
                ("=CAS2SMILES(A2)", "CAS2SMILES"),
                ("=CAS2SMILES(\"50-78-2\")", "CAS2SMILES"),
                ("=SMILES2CAS(A2)", "SMILES2CAS"),
                ("=SMILES2CAS(\"CCO\")", "SMILES2CAS"),
                ("=CAS2NAME(A2)", "CAS2NAME"),
                ("=CAS2NAME(\"50-78-2\")", "CAS2NAME"),
                ("=NAME2CAS(A2)", "NAME2CAS"),
                ("=NAME2CAS(\"Aspirin\")", "NAME2CAS"),
                ("=NAME2SMILES(A2)", "NAME2SMILES"),
                ("=SMILES2NAME(A2)", "SMILES2NAME"),
                ("=INCHI2SMILES(A2)", "INCHI2SMILES"),
                ("=INCHI2INCHIKEY(A2)", "INCHI2INCHIKEY"),
                ("=SMILES2INCHI(A2)", "SMILES2INCHI"),
                ("=SMILES2INCHIKEY(A2)", "SMILES2INCHIKEY"),
                ("=SMILES2MW(A2)", "SMILES2MW"),
                ("=SMILES2MW(\"CCO\")", "SMILES2MW"),
                ("=SMILES.MATCH(A2, \"c1ccccc1\")", "SMILES.MATCH"),
                ("=TRIM(A2)", "TRIM"),
                ("=A2", "=A2")
            ];
            foreach (var (bf, expectedKeyword) in blockedFormulaCases)
            {
                var bp = ExcelFormulaRewriter.PlanInCellEdit(bf, "CCO");
                Check(bp.Mode == InCellEditMode.Blocked &&
                      !string.IsNullOrWhiteSpace(bp.BlockMessage) &&
                      bp.BlockMessage!.IndexOf(expectedKeyword, StringComparison.OrdinalIgnoreCase) >= 0,
                    $"Expected Blocked with '{expectedKeyword}' for '{bf}', got mode={bp.Mode}, msg='{bp.BlockMessage}'");
                Check(!ExcelFormulaRewriter.TryBuildInCellEditWrite(bp, bf, "CCCO", false, BuildExpr, out _),
                    $"TryBuildInCellEditWrite must reject Blocked plan for '{bf}'");
                cases++;
            }

            // Preload helper preserves short valid SMILES (CO, O, CCO), InChI, and strips SMILES: prefix while skipping non-SMILES text
            Check(ExcelStructureManager.ResolveKetcherPreloadFromCellText("CCO") == "CCO", "Preload CCO");
            Check(ExcelStructureManager.ResolveKetcherPreloadFromCellText("CO") == "CO", "Preload short valid SMILES CO");
            Check(ExcelStructureManager.ResolveKetcherPreloadFromCellText("SMILES:CCO") == "CCO", "Preload SMILES: prefix");
            Check(ExcelStructureManager.ResolveKetcherPreloadFromCellText("InChI=1S/C2H6O/c1-2-3/h3H,2H2,1H3") == "CCO", "Preload InChI -> SMILES");
            Check(ExcelStructureManager.ResolveKetcherPreloadFromCellText("Hello World") == "", "Skip plain text note on preload");
            Check(ExcelStructureManager.ResolveKetcherPreloadFromCellText("50-78-2") == "", "Skip raw CAS text on preload");
            Check(ExcelStructureManager.ResolveKetcherPreloadFromCellText("12345") == "", "Skip number text on preload");
            cases += 7;
        }

        // 5. Composite formulas -> SkippedComposite; non-image formulas & quoted sheet names -> NotApplicable
        string[] compositeFormulas =
        [
            "=IF(A2<>\"\", SMILES2IMG(A2), \"\")",
            "=IFERROR(SMILES2IMG(A2, \"theme=bw\"), \"\")",
            "=LET(s, A2, SMILES2IMG(s))",
            "=SWITCH(B2, 1, SMILES2IMG(A2), 2, SMILES2IMG(NAME2SMILES(A2)))",
            "=IF(A2>0, SMILES2IMG(B2), SMILES2IMG(NAME2SMILES(C2)))",
            "=IF(A2>0, SMILES2IMG.FLOAT(B2), \"\")",
            "=IFNA(SMILES2IMG(NAME2SMILES(\"Aspirin\")), \"N/A\")",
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
            "=INCHI2INCHIKEY(A2)",
            "=INCHI2IMG(A2)",
            "=INCHI2IMG.FLOAT(A2)",
            "=NAME2IMG(A2)",
            "=NAME2IMG.FLOAT(A2)",
            "=CAS2IMG(A2)",
            "=CAS2IMG.FLOAT(A2)",
            "=CAS2SMILES(\"50-78-2\")",
            "=SMILES2CAS(A2)",
            "=CAS2NAME(\"50-78-2\")",
            "=NAME2CAS(\"Aspirin\")",
            "=KET2IMG(A2)",
            "=KET2FORMULA(A2)",
            "=NAME2SMILES(\"Aspirin\")",
            "=\"SMILES2IMG(A2)\"",
            "=IF(A2=\"SMILES2IMG(B2)\", 1, 0)",
            "='SMILES2IMG(1)'!A1",
            "=SUM('SMILES2IMG(2)'!B2:B10)"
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
            RenderOptions.Parse("carbon=all"),
            RenderOptions.Parse("preset=acs"),
            RenderOptions.Parse("preset=patent"),
            RenderOptions.Parse("preset=dark"),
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

        // 7. All 22 Excel-DNA [ExcelFunction] registration, category, tooltip (<255 char), MacroType & argument contracts (23 cases)
        var allFunctions = typeof(Functions).GetMethods(BindingFlags.Public | BindingFlags.Static)
            .Concat(typeof(FloatFunctions).GetMethods(BindingFlags.Public | BindingFlags.Static))
            .Select(m => (Method: m, Attr: m.GetCustomAttribute<ExcelFunctionAttribute>()))
            .Where(x => x.Attr != null)
            .ToList();

        Check(allFunctions.Count == 22, $"Expected exact 22 registered Excel UDFs, found {allFunctions.Count}");
        Check(!allFunctions.Any(f => f.Attr!.Name!.StartsWith("KET", StringComparison.OrdinalIgnoreCase)),
            "No legacy KET2* or KET.MATCH Excel UDFs remain registered");
        var registeredInchiUdfs = allFunctions
            .Select(f => f.Attr!.Name!)
            .Where(n => n.StartsWith("INCHI", StringComparison.OrdinalIgnoreCase))
            .OrderBy(n => n, StringComparer.OrdinalIgnoreCase)
            .ToArray();
        Check(registeredInchiUdfs.SequenceEqual(["INCHI2INCHIKEY", "INCHI2SMILES"]),
            "Only INCHI2SMILES and INCHI2INCHIKEY bridge UDFs are registered, got: " + string.Join(", ", registeredInchiUdfs));
        var registeredNameUdfs = allFunctions
            .Select(f => f.Attr!.Name!)
            .Where(n => n.IndexOf("NAME", StringComparison.OrdinalIgnoreCase) >= 0)
            .OrderBy(n => n, StringComparer.OrdinalIgnoreCase)
            .ToArray();
        Check(registeredNameUdfs.SequenceEqual(["CAS2NAME", "NAME2CAS", "NAME2SMILES", "SMILES2NAME"]),
            "Only CAS2NAME, NAME2CAS, NAME2SMILES, and SMILES2NAME UDFs are registered (no NAME2IMG), got: " + string.Join(", ", registeredNameUdfs));
        var registeredCasUdfs = allFunctions
            .Select(f => f.Attr!.Name!)
            .Where(n => n.IndexOf("CAS", StringComparison.OrdinalIgnoreCase) >= 0)
            .OrderBy(n => n, StringComparer.OrdinalIgnoreCase)
            .ToArray();
        Check(registeredCasUdfs.SequenceEqual(["CAS2NAME", "CAS2SMILES", "NAME2CAS", "SMILES2CAS"]),
            "Only CAS2NAME, CAS2SMILES, NAME2CAS, and SMILES2CAS UDFs are registered (no CAS2IMG / CAS.VALID), got: " + string.Join(", ", registeredCasUdfs));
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
                Check(ExcelStructureManager.TryBuildFormulaStringExpression(sample, out var expr, showWarning: false),
                    $"FormulaStringExpression succeeded for len={sample.Length}");
                Check(ExcelStructureManager.ParseFormulaStringExpression(expr) == sample,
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
            Check(!ExcelStructureManager.TryBuildFormulaStringExpression(new string('X', 8500), out _, showWarning: false),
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
                        var info = MoleculeRenderer.TryGetMoleculeInfo(sm);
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

        PassStrictUnitSuite("Strict Unit 6: Excel FormulaRewriter, Geometry/Cache Helpers & 22 UDF Contracts", cases, 300);
    }
}
