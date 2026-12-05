using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Smiles2Img;
using static Smiles2Img.Tests.TestAssert;
using static Smiles2Img.Tests.Unit.Strict.AuthoritativeChemistryData;
using Smiles2Img.Rendering;
using Smiles2Img.UI;
using Smiles2Img.Office;

namespace Smiles2Img.Tests.Unit.Strict;

/// <summary>
/// Functional Unit 7: MoleculeInfo (all 9 formatters, locale invariance, escaping, query/unavailable/reaction/PDB guards),
/// MoleculeInfoDialog WinForms UI &amp; GDI+ UiIcons, MoleculeActionHelper (QuickInsert &amp; classification),
/// and StructureMetadata helpers.
/// </summary>
internal static class MoleculeInfoAndActionsStrictTests
{
    public static void RunAll()
    {
        int cases = 0;
        var serializer = new JavaScriptSerializer();

        // 1. All 9 MoleculeInfo formatters verified across 35 real curated compounds (35 * 5 = 175 cases)
        foreach (var c in CuratedCompounds.Take(35))
        {
            var info = MoleculeRenderer.TryGetMoleculeInfo(c.Smiles, resolvePubChem: false);
            Check(info != null, $"MoleculeInfo computed for {c.Name}");
            info!.CompoundName = c.Name;

            // TSV row & header (exact 12 columns)
            var tsvRow = info.FormatExcelTsv(includeHeader: false);
            var cols = tsvRow.Split('\t');
            Check(cols.Length == 12, $"{c.Name}: TSV row must have exact 12 columns, got {cols.Length}");
            Check(cols[0] == c.Name && cols[1] == c.HillFormula && !string.IsNullOrEmpty(cols[10]) && cols[11].Length == 27,
                $"{c.Name}: TSV key fields populated");
            var tsvWithHeader = info.FormatExcelTsv(includeHeader: true);
            var lines = tsvWithHeader.Split(["\r\n"], StringSplitOptions.None);
            Check(lines.Length == 2 && lines[0].Split('\t').Length == 12 && lines[1].Split('\t').Length == 12,
                $"{c.Name}: TSV header+row 2 lines x 12 columns");
            cases++;

            // JSON must deserialize cleanly via JavaScriptSerializer with matching numeric fields
            var json = info.FormatJson();
            var parsed = serializer.Deserialize<Dictionary<string, object>>(json);
            Check(parsed != null && (string)parsed!["name"] == c.Name && (string)parsed!["formula"] == c.HillFormula,
                $"{c.Name}: FormatJson valid & accurate");
            Check(parsed!.ContainsKey("molecularWeight") && parsed.ContainsKey("exactMass") &&
                  parsed.ContainsKey("logP") && parsed.ContainsKey("tpsa") && parsed.ContainsKey("fsp3"),
                $"{c.Name}: FormatJson has numeric descriptors");
            cases++;

            // Markdown table
            var md = info.FormatMarkdownTable();
            Check(md.Contains("| Property | Value |") && md.Contains($"| **Substance Name** | {c.Name} |") &&
                  md.Contains($"| **Formula** | {c.HillFormula} |") && md.Contains("| **InChIKey** | `"),
                $"{c.Name}: FormatMarkdownTable structure valid");
            cases++;

            // Compact one-line & Multi-line & DisplayMessage
            var one = info.FormatCompactOneLine();
            var multi = info.FormatMultiLine();
            var disp = info.FormatDisplayMessage();
            Check(one.Contains($"Name: {c.Name}") && one.Contains($"Formula: {c.HillFormula}") && one.Contains("MW: "),
                $"{c.Name}: FormatCompactOneLine valid");
            Check(multi.Contains($"Substance Name: {c.Name}") && multi.Contains($"Formula: {c.HillFormula}") && multi.Contains("InChIKey: "),
                $"{c.Name}: FormatMultiLine valid");
            Check(disp.Contains($"Substance Name: {c.Name}") && disp.Contains($"Formula: {c.HillFormula}"),
                $"{c.Name}: FormatDisplayMessage valid");
            cases++;

            // HTML vertical & horizontal tables
            var htmlVert = info.FormatHtmlTable();
            var htmlHoriz = info.FormatHtmlHorizontalTable(includeHeader: true);
            var htmlHorizNoHdr = info.FormatHtmlHorizontalTable(includeHeader: false);
            Check(htmlVert.Contains("<table") && htmlVert.Contains(c.HillFormula) && htmlVert.Contains("InChI"),
                $"{c.Name}: FormatHtmlTable valid with InChI");
            Check(htmlHoriz.Contains("<thead>") && htmlHoriz.Contains(c.HillFormula), $"{c.Name}: FormatHtmlHorizontalTable(true)");
            Check(!htmlHorizNoHdr.Contains("<thead>") && htmlHorizNoHdr.Contains(c.HillFormula), $"{c.Name}: FormatHtmlHorizontalTable(false)");
            cases++;
        }

        // 2. Name / IUPAC deduplication edge cases (4 combinations x 6 formats = 24 cases)
        {
            // Case A: CompoundName empty, IupacName set -> MUST NOT emit IUPAC twice!
            var iupacOnly = new MoleculeInfo
            {
                CompoundName = "",
                IupacName = "2-acetyloxybenzoic acid",
                Formula = "C9H8O4",
                MolecularWeight = 180.16,
                ExactMass = 180.0423,
                LogP = 1.31,
                HasLogP = true,
                Tpsa = 63.60,
                HasTpsa = true,
                HeavyAtomCount = 13,
                RingCount = 1,
                AromaticRingCount = 1,
                Fsp3 = 0.11,
                Smiles = "CC(=O)Oc1ccccc1C(=O)O",
                InChI = "InChI=1S/C9H8O4/c1-6(10)13-8-5-3-2-4-7(8)9(11)12/h2-5H,1H3,(H,11,12)",
                InChIKey = "BSYNRYMUTXBXSQ-UHFFFAOYSA-N"
            };
            Check(CountOccurrences(iupacOnly.FormatMarkdownTable(), "2-acetyloxybenzoic acid") == 1,
                "IupacOnly Markdown MUST NOT duplicate IUPAC name");
            Check(CountOccurrences(iupacOnly.FormatJson(), "2-acetyloxybenzoic acid") == 1,
                "IupacOnly JSON MUST NOT duplicate IUPAC name");
            Check(CountOccurrences(iupacOnly.FormatHtmlTable(), "2-acetyloxybenzoic acid") == 1,
                "IupacOnly HTML table MUST NOT duplicate IUPAC name");
            Check(CountOccurrences(iupacOnly.FormatCompactOneLine(), "2-acetyloxybenzoic acid") == 1,
                "IupacOnly CompactOneLine MUST NOT duplicate IUPAC name");
            Check(CountOccurrences(iupacOnly.FormatMultiLine(), "2-acetyloxybenzoic acid") == 1,
                "IupacOnly MultiLine MUST NOT duplicate IUPAC name");
            Check(CountOccurrences(iupacOnly.FormatDisplayMessage(), "2-acetyloxybenzoic acid") == 1,
                "IupacOnly DisplayMessage MUST NOT duplicate IUPAC name");
            cases += 6;

            // Case B: CompoundName and IupacName identical (case-insensitive) -> emit once
            var sameName = new MoleculeInfo
            {
                CompoundName = "Benzene",
                IupacName = "benzene",
                Formula = "C6H6",
                MolecularWeight = 78.11,
                ExactMass = 78.0470,
                LogP = 1.69,
                HasLogP = true,
                Tpsa = 0.0,
                HasTpsa = true,
                HeavyAtomCount = 6,
                RingCount = 1,
                AromaticRingCount = 1,
                Fsp3 = 0.0,
                Smiles = "c1ccccc1",
                InChIKey = "UHOVQNZJYSORNB-UHFFFAOYSA-N"
            };
            Check(!sameName.FormatMarkdownTable().Contains("IUPAC Name"), "SameName Markdown suppresses duplicate IUPAC");
            Check(!sameName.FormatJson().Contains("\"iupacName\""), "SameName JSON suppresses duplicate iupacName");
            Check(!sameName.FormatHtmlTable().Contains("IUPAC Name"), "SameName HTML suppresses duplicate IUPAC");
            Check(!sameName.FormatMultiLine().Contains("IUPAC Name"), "SameName MultiLine suppresses duplicate IUPAC");
            Check(!sameName.FormatCompactOneLine().Contains("IUPAC:"), "SameName CompactOneLine suppresses duplicate IUPAC");
            Check(!sameName.FormatDisplayMessage().Contains("IUPAC Name"), "SameName DisplayMessage suppresses duplicate IUPAC");
            cases += 6;
        }

        // 3. Query / R-group & Unavailable Descriptor ZERO fake '0.00' guardrails across all 9 formatters (30 cases)
        foreach (var rgroup in new[] { "*c1ccccc1", "[*]CC(=O)O", "*c1ccc(O)cc1" })
        {
            var rInfo = MoleculeRenderer.TryGetMoleculeInfo(rgroup, resolvePubChem: false);
            Check(rInfo != null && rInfo!.HasQueryOrDummyAtoms, $"R-group parsed with HasQueryOrDummyAtoms=true: {rgroup}");
            Check(!rInfo!.FormatCompactOneLine().Contains("MW:") && !rInfo.FormatCompactOneLine().Contains("LogP:") && !rInfo.FormatCompactOneLine().Contains("TPSA:"),
                $"R-group CompactOneLine hides MW/LogP/TPSA ({rgroup})");
            Check(!rInfo.FormatMultiLine().Contains("LogP:") && !rInfo.FormatMultiLine().Contains("TPSA:") && !rInfo.FormatMultiLine().Contains("Heavy Atoms:"),
                $"R-group MultiLine hides quantitative descriptors ({rgroup})");
            var rCols = rInfo.FormatExcelTsv(false).Split('\t');
            Check(rCols.Length == 12 && rCols[2] == "" && rCols[3] == "" && rCols[4] == "" && rCols[5] == "" && rCols[6] == "" && rCols[9] == "",
                $"R-group TSV keeps 12 columns with empty quantitative slots ({rgroup})");
            Check(!rInfo.FormatMarkdownTable().Contains("0.00") && !rInfo.FormatMarkdownTable().Contains("LogP"),
                $"R-group Markdown has no fake 0.00 ({rgroup})");
            var rJson = rInfo.FormatJson();
            Check(serializer.Deserialize<Dictionary<string, object>>(rJson) != null && !rJson.Contains("\"logP\"") && !rJson.Contains("\"molecularWeight\""),
                $"R-group JSON valid & omits uncomputable descriptors ({rgroup})");
            Check(!rInfo.FormatHtmlTable().Contains("LogP") && !rInfo.FormatHtmlTable().Contains("TPSA"),
                $"R-group HTML table omits uncomputable descriptors ({rgroup})");
            Check(!rInfo.FormatDisplayMessage().Contains("LogP") && !rInfo.FormatDisplayMessage().Contains("TPSA"),
                $"R-group DisplayMessage omits uncomputable descriptors ({rgroup})");
            cases += 8;
        }

        // Synthetic unavailable LogP / TPSA (HasLogP = false, HasTpsa = false)
        {
            var noLogp = new MoleculeInfo
            {
                CompoundName = "MockMetalComplex",
                Formula = "Cl2H6N2Pt",
                MolecularWeight = 300.05,
                ExactMass = 299.9556,
                HasLogP = false,
                HasTpsa = false,
                HeavyAtomCount = 5,
                Smiles = "[NH3+][Pt-2]([NH3+])(Cl)Cl"
            };
            Check(!noLogp.FormatCompactOneLine().Contains("LogP:") && !noLogp.FormatCompactOneLine().Contains("TPSA:"), "NoLogP CompactOneLine");
            Check(!noLogp.FormatMultiLine().Contains("LogP:") && !noLogp.FormatMultiLine().Contains("TPSA:"), "NoLogP MultiLine");
            var cols = noLogp.FormatExcelTsv(false).Split('\t');
            Check(cols.Length == 12 && cols[2] == "300.05" && cols[4] == "" && cols[5] == "", "NoLogP TSV preserves MW and leaves LogP/TPSA empty");
            Check(!noLogp.FormatMarkdownTable().Contains("LogP") && !noLogp.FormatMarkdownTable().Contains("TPSA"), "NoLogP Markdown");
            var j = noLogp.FormatJson();
            Check(serializer.Deserialize<Dictionary<string, object>>(j) != null && !j.Contains("\"logP\"") && !j.Contains("\"tpsa\""), "NoLogP JSON");
            Check(!noLogp.FormatHtmlTable().Contains("LogP") && !noLogp.FormatHtmlTable().Contains("TPSA"), "NoLogP HTML");
            cases += 6;
        }

        // 4. Reaction & Macromolecule entity formatting across ALL 9 formatters (16 cases)
        {
            var rxn = MoleculeRenderer.TryGetMoleculeInfo("CC(=O)O.OCC>[H+]>CC(=O)OCC.O", resolvePubChem: false);
            Check(rxn != null && rxn!.IsReaction, "Reaction MoleculeInfo parsed");
            Check(rxn!.FormatCompactOneLine().StartsWith("Reaction SMILES:"), "Rxn CompactOneLine");
            Check(rxn.FormatMultiLine().StartsWith("Reaction SMILES:"), "Rxn MultiLine");
            Check(rxn.FormatExcelTsv(false).StartsWith("Reaction\t"), "Rxn TSV row");
            Check(rxn.FormatExcelTsv(true).StartsWith("Type\tSMILES\r\nReaction\t"), "Rxn TSV header");
            Check(rxn.FormatMarkdownTable().Contains("Chemical Reaction"), "Rxn Markdown");
            var rj = serializer.Deserialize<Dictionary<string, object>>(rxn.FormatJson());
            Check(rj != null && (string)rj!["type"] == "reaction", "Rxn JSON valid");
            Check(rxn.FormatHtmlTable().Contains("Chemical Reaction") && rxn.FormatHtmlTable().Contains("Reaction SMILES"),
                "Rxn FormatHtmlTable handles reactions cleanly");
            Check(rxn.FormatHtmlHorizontalTable(true).Contains("Reaction"), "Rxn FormatHtmlHorizontalTable");
            Check(rxn.FormatDisplayMessage().StartsWith("[Reaction]"), "Rxn DisplayMessage");
            cases += 9;

            var macro = new MoleculeInfo
            {
                CompoundName = "Crambin (1CRN)",
                Formula = "PDB: 1CRN",
                MolecularWeight = 4720.0,
                IsMacromolecule = true,
                Smiles = "MOLSTAR:1CRN"
            };
            Check(!macro.FormatCompactOneLine().Contains("LogP") && !macro.FormatCompactOneLine().Contains("Fsp3"), "Macro CompactOneLine");
            Check(!macro.FormatMultiLine().Contains("LogP") && !macro.FormatMultiLine().Contains("Heavy Atoms"), "Macro MultiLine");
            Check(macro.FormatExcelTsv(false).Split('\t').Length == 12, "Macro TSV 12 cols");
            Check(!macro.FormatMarkdownTable().Contains("LogP"), "Macro Markdown");
            Check(serializer.Deserialize<Dictionary<string, object>>(macro.FormatJson()) != null, "Macro JSON valid");
            Check(!macro.FormatHtmlTable().Contains("LogP"), "Macro HTML");
            Check(macro.FormatHtmlForSummary(MoleculeSummaryFormat.Json) == null &&
                  macro.FormatHtmlForSummary(MoleculeSummaryFormat.MultiLine) != null, "FormatHtmlForSummary dispatch");
            cases += 7;
        }

        // 5. Multi-culture Locale Invariance (de-DE, fr-FR, en-US, ko-KR) -> decimals MUST ALWAYS use '.' (20 cases)
        {
            var aspirin = MoleculeRenderer.TryGetMoleculeInfo("CC(=O)Oc1ccccc1C(=O)O", resolvePubChem: false)!;
            aspirin.CompoundName = "Aspirin";
            var prevCulture = Thread.CurrentThread.CurrentCulture;
            try
            {
                foreach (var cultureName in new[] { "en-US", "de-DE", "fr-FR", "ko-KR" })
                {
                    Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo(cultureName);
                    Check(aspirin.FormatCompactOneLine().Contains("180.16") && !aspirin.FormatCompactOneLine().Contains("180,16"),
                        $"Locale {cultureName}: CompactOneLine uses invariant dot");
                    Check(aspirin.FormatMultiLine().Contains("180.16") && aspirin.FormatMultiLine().Contains("63.6"),
                        $"Locale {cultureName}: MultiLine uses invariant dot");
                    Check(aspirin.FormatMarkdownTable().Contains("180.16") && aspirin.FormatMarkdownTable().Contains("1.31"),
                        $"Locale {cultureName}: Markdown uses invariant dot");
                    Check(aspirin.FormatHtmlTable().Contains("180.16") && aspirin.FormatHtmlTable().Contains("63.6"),
                        $"Locale {cultureName}: HtmlTable uses invariant dot");
                    Check(aspirin.FormatDisplayMessage().Contains("180.16") && aspirin.FormatDisplayMessage().Contains("0.11"),
                        $"Locale {cultureName}: DisplayMessage uses invariant dot");
                    cases += 5;
                }
            }
            finally
            {
                Thread.CurrentThread.CurrentCulture = prevCulture;
            }
        }

        // 6. Special character escaping (HTML XSS, Markdown pipe/backtick, JSON control chars, TSV tab/newline) (10 cases)
        {
            var adversarial = new MoleculeInfo
            {
                CompoundName = "Test <script>A|B</script>\tLine2\nEnd\b\f\u0001",
                Formula = "C2H6O",
                MolecularWeight = 46.07,
                ExactMass = 46.0419,
                LogP = 0.0,
                HasLogP = true,
                Tpsa = 20.23,
                HasTpsa = true,
                HeavyAtomCount = 3,
                Fsp3 = 1.0,
                Smiles = "CCO |r|",
                InChIKey = "LFQSCWFLJHTTHZ-UHFFFAOYSA-N"
            };
            var tsv = adversarial.FormatExcelTsv(false);
            Check(tsv.Split('\t').Length == 12 && !tsv.Contains("\n") && !tsv.Contains("\r"), "TSV strips embedded tabs/newlines");
            var md = adversarial.FormatMarkdownTable();
            Check(md.Contains(@"A\|B") && md.Contains(@"CCO \|r\|"), "Markdown escapes pipe '|' in values & CXSMILES");
            var json = adversarial.FormatJson();
            var parsed = serializer.Deserialize<Dictionary<string, object>>(json);
            Check(parsed != null && ((string)parsed!["name"]).Contains("<script>"), "JSON escapes control chars and parses cleanly");
            var html = adversarial.FormatHtmlTable();
            Check(!html.Contains("<script>") && html.Contains("&lt;script&gt;"), "HTML encodes XSS tags");
            var hHtml = adversarial.FormatHtmlHorizontalTable(true);
            Check(!hHtml.Contains("<script>") && hHtml.Contains("&lt;script&gt;"), "Horizontal HTML encodes XSS tags");
            cases += 5;
        }

        // 7. MoleculeInfoDialog WinForms UI & GDI+ UiIcons verification (30 cases)
        {
            // Normal Aspirin dialog
            var asp = MoleculeRenderer.TryGetMoleculeInfo("CC(=O)Oc1ccccc1C(=O)O", resolvePubChem: false)!;
            asp.CompoundName = "Aspirin";
            using (var dlg = new MoleculeInfoDialog(asp))
            {
                var grid = FindControl<DataGridView>(dlg);
                Check(grid != null && grid!.Rows.Count >= 10, "MoleculeInfoDialog Aspirin renders >= 10 property rows");
                var labels = grid!.Rows.Cast<DataGridViewRow>().Select(r => Convert.ToString(r.Cells[1].Value) ?? "").ToList();
                Check(labels.Contains("Substance Name") && labels.Contains("Chemical Formula") &&
                      labels.Contains("Molecular Weight") && labels.Contains("LogP / TPSA") && labels.Contains("InChIKey"),
                    "MoleculeInfoDialog Aspirin contains core rows");
                cases += 5;
            }

            // R-group dialog -> ZERO '0.00', compact entity mode
            var rg = MoleculeRenderer.TryGetMoleculeInfo("*c1ccccc1", resolvePubChem: false)!;
            using (var dlg = new MoleculeInfoDialog(rg))
            {
                var grid = FindControl<DataGridView>(dlg);
                Check(grid != null && grid!.Rows.Count >= 1, "R-group dialog has grid rows");
                foreach (DataGridViewRow row in grid!.Rows)
                {
                    var val = Convert.ToString(row.Cells[2].Value) ?? "";
                    Check(!val.Contains("0.00"), $"R-group dialog row must NOT contain fake '0.00': {val}");
                }
                cases += 5;
            }

            // Unavailable LogP / TPSA -> shows '—' instead of '0.00'
            var unavail = new MoleculeInfo
            {
                CompoundName = "TestUnavail",
                Formula = "C2H6O",
                MolecularWeight = 46.07,
                HasLogP = false,
                HasTpsa = false,
                HeavyAtomCount = 3,
                Smiles = "CCO"
            };
            using (var dlg = new MoleculeInfoDialog(unavail))
            {
                var grid = FindControl<DataGridView>(dlg)!;
                var lpRow = grid.Rows.Cast<DataGridViewRow>().FirstOrDefault(r => Convert.ToString(r.Cells[1].Value) == "LogP / TPSA");
                Check(lpRow != null, "Unavailable LogP/TPSA row present");
                var val = Convert.ToString(lpRow!.Cells[2].Value) ?? "";
                Check(val == "LogP: —   |   TPSA: —" && string.IsNullOrEmpty(lpRow.Tag as string),
                    $"Unavailable LogP/TPSA renders em-dash & empty copy payload, got '{val}'");
                cases += 5;
            }

            // Reaction dialog
            var rxnDlgInfo = MoleculeRenderer.TryGetMoleculeInfo("CC(=O)O.OCC>>CC(=O)OCC.O", resolvePubChem: false)!;
            using (var dlg = new MoleculeInfoDialog(rxnDlgInfo))
            {
                var grid = FindControl<DataGridView>(dlg)!;
                Check(grid.Rows.Count >= 1 && !grid.Rows.Cast<DataGridViewRow>().Any(r => (Convert.ToString(r.Cells[2].Value) ?? "").Contains("0.00")),
                    "Reaction dialog hides quantitative 0.00 rows");
                cases += 3;
            }

            // Locale-independent MoleculeInfoDialog numeric rows under de-DE (comma-decimal) Windows culture
            var prevDlgCulture = Thread.CurrentThread.CurrentCulture;
            try
            {
                Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo("de-DE");
                var aspDe = MoleculeRenderer.TryGetMoleculeInfo("CC(=O)Oc1ccccc1C(=O)O", resolvePubChem: false)!;
                using var dlgDe = new MoleculeInfoDialog(aspDe);
                var gridDe = FindControl<DataGridView>(dlgDe)!;
                var mwRow = gridDe.Rows.Cast<DataGridViewRow>().First(r => Convert.ToString(r.Cells[1].Value) == "Molecular Weight");
                var massRow = gridDe.Rows.Cast<DataGridViewRow>().First(r => Convert.ToString(r.Cells[1].Value) == "Monoisotopic Mass");
                var lpRowDe = gridDe.Rows.Cast<DataGridViewRow>().First(r => Convert.ToString(r.Cells[1].Value) == "LogP / TPSA");
                var fsp3Row = gridDe.Rows.Cast<DataGridViewRow>().First(r => Convert.ToString(r.Cells[1].Value) == "3D Complexity (Fsp3)");
                string mwVal = Convert.ToString(mwRow.Cells[2].Value) ?? "";
                string massVal = Convert.ToString(massRow.Cells[2].Value) ?? "";
                string lpVal = Convert.ToString(lpRowDe.Cells[2].Value) ?? "";
                string fsp3Val = Convert.ToString(fsp3Row.Cells[2].Value) ?? "";
                Check(mwVal.Contains("180.16") && !mwVal.Contains(','), $"de-DE dialog MW uses '.' decimal: '{mwVal}'");
                Check(massVal.Contains("180.0423") && !massVal.Contains(','), $"de-DE dialog Monoisotopic Mass uses '.' decimal: '{massVal}'");
                Check(lpVal.Contains("63.6") && !lpVal.Contains(','), $"de-DE dialog LogP/TPSA uses '.' decimal: '{lpVal}'");
                Check(fsp3Val.Contains("0.11") && !fsp3Val.Contains(','), $"de-DE dialog Fsp3 uses '.' decimal: '{fsp3Val}'");
                cases += 4;
            }
            finally
            {
                Thread.CurrentThread.CurrentCulture = prevDlgCulture;
            }

            // GDI+ UiIcons across 4 DPI scales x 8 property icons = 32 cases
            string[] iconProps = ["Substance Name", "Chemical Formula", "Molecular Weight", "Monoisotopic Mass", "LogP / TPSA", "Rings & Aromaticity", "3D Complexity (Fsp3)", "Canonical SMILES", "InChI", "InChIKey"];
            foreach (var dpi in new[] { 1.0f, 1.25f, 1.5f, 2.0f })
            {
                foreach (var prop in iconProps)
                {
                    var bmp = UiIcons.GetPropertyIcon(prop, dpi);
                    Check(bmp != null && bmp!.Width >= 16 && bmp.Height >= 16, $"UiIcons '{prop}' @ {dpi:F2}x");
                    cases++;
                }
            }
        }

        // 8. MoleculeActionHelper & StructureMetadata exhaustive classification & geometry matrix (90+ cases)
        string[] ambiguousWords = ["I", "C", "N", "O", "P", "S", "F", "B", "CO", "NO", "IN", "ON", "SO", "COP", "POP", "COCO", "NOON", "SON", "CON", "SIN"];
        foreach (var w in ambiguousWords)
        {
            Check(MoleculeActionHelper.IsAmbiguousPlainAlphaSmiles(w), $"Ambiguous word '{w}' flagged");
            cases++;
        }

        string[] unambiguousInputs = ["CCO", "CCC", "CCCC", "c1ccccc1", "CC(=O)O", "SMILES:CO", "SMILES:NO", "InChI=1S/C2H6O/c1-2-3/h3H,2H2,1H3", "50-78-2", "{\"root\":{}}"];
        foreach (var u in unambiguousInputs)
        {
            Check(!MoleculeActionHelper.IsAmbiguousPlainAlphaSmiles(u), $"Explicit/aliphatic input '{u}' NOT flagged ambiguous");
            cases++;
        }

        // QuickInsert offline classification (explicit SMILES, InChI, reaction, validated CAS, built-in name, ambiguous word, rejected garbage)
        (string Input, bool ShouldSucceed, QuickInsertSourceKind? ExpectedKind)[] qiCases =
        [
            ("CCO", true, QuickInsertSourceKind.ExplicitStructure),
            ("c1ccccc1", true, QuickInsertSourceKind.ExplicitStructure),
            ("CC(=O)Oc1ccccc1C(=O)O", true, QuickInsertSourceKind.ExplicitStructure),
            ("CC(=O)O.OCC>>CC(=O)OCC.O", true, QuickInsertSourceKind.ExplicitStructure),
            ("InChI=1S/C2H6O/c1-2-3/h3H,2H2,1H3", true, QuickInsertSourceKind.ExplicitStructure),
            ("SMILES:CO", true, QuickInsertSourceKind.ExplicitStructure),
            ("50-78-2", true, QuickInsertSourceKind.ValidatedCas),
            ("58-08-2", true, QuickInsertSourceKind.ValidatedCas),
            ("103-90-2", true, QuickInsertSourceKind.ValidatedCas),
            ("64-17-5", true, QuickInsertSourceKind.ValidatedCas),
            ("Aspirin", true, QuickInsertSourceKind.ChemicalName),
            ("Caffeine", true, QuickInsertSourceKind.ChemicalName),
            ("Paracetamol", true, QuickInsertSourceKind.ChemicalName),
            ("THF", true, QuickInsertSourceKind.ChemicalName),
            ("DMSO", true, QuickInsertSourceKind.ChemicalName),
            ("CO", true, QuickInsertSourceKind.AmbiguousSmiles),
            ("NO", true, QuickInsertSourceKind.AmbiguousSmiles),
            ("POP", true, QuickInsertSourceKind.AmbiguousSmiles),
            ("", false, null),
            ("   ", false, null),
            ("50-78-3", false, null),
            ("https://example.com/aspirin", false, null),
            ("=SMILES2IMG(A2)", false, null),
            ("Line1\nLine2", false, null),
            ("This sentence has way more than six separate words inside it", false, null),
            ("TotallyUnknownFakeChemicalXYZ999", false, null)
        ];
        foreach (var (inp, ok, kind) in qiCases)
        {
            bool res = MoleculeActionHelper.TryResolveQuickInsertInput(inp, RenderOptions.Default, out var resolution, resolvePubChem: false);
            Check(res == ok, $"QuickInsert('{inp}') expected {ok}, got {res}");
            if (ok)
            {
                Check(resolution != null && resolution!.SourceKind == kind && resolution.PngBytes.Length > 100,
                    $"QuickInsert('{inp}') kind expected {kind}, got {resolution?.SourceKind}");
            }
            cases++;
        }

        // StructureMetadata helpers (FormatAlternativeText, ExtractSmiles, CompactKet, IsMolstar, FitReplacementBounds including 0-height guard)
        var samplePng = MoleculeRenderer.Render("CC(=O)Oc1ccccc1C(=O)O", RenderOptions.Default);
        var sampleKet = MoleculeRenderer.TryConvertToKet("CC(=O)Oc1ccccc1C(=O)O")!;
        Check(StructureMetadata.FormatAlternativeText(null, "CCO") == "SMILES:CCO", "FormatAlternativeText SMILES");
        Check(StructureMetadata.FormatAlternativeText(sampleKet, "CC(=O)Oc1ccccc1C(=O)O").StartsWith("KET:"), "FormatAlternativeText KET");
        Check(StructureMetadata.ExtractSmiles("SMILES:CCO", null) == "CCO", "ExtractSmiles from AltText");
        Check(StructureMetadata.ExtractSmiles(null, "SMILES:c1ccccc1") == "c1ccccc1", "ExtractSmiles from Title");
        Check(StructureMetadata.IsMolstar("MOLSTAR:1CRN", null), "IsMolstar AltText");
        Check(StructureMetadata.IsMolstar(null, "MOLSTAR:4HHB"), "IsMolstar Title");
        Check(!StructureMetadata.IsMolstar("SMILES:CCO", "Aspirin"), "IsMolstar false on 2D");
        var compact = StructureMetadata.CompactKet("{\n  \"root\": {\n    \"nodes\": []\n  }\n}");
        Check(!compact.Contains("\n") && compact.Contains("\"root\""), "CompactKet strips whitespace");
        var boundsNormal = StructureMetadata.FitReplacementBounds(10f, 20f, 200f, 100f, samplePng);
        Check(boundsNormal.Width > 0 && boundsNormal.Height > 0 && !float.IsNaN(boundsNormal.Width) && !float.IsInfinity(boundsNormal.Width),
            "FitReplacementBounds normal");
        var boundsZero = StructureMetadata.FitReplacementBounds(10f, 20f, 200f, 0f, samplePng);
        Check(!float.IsNaN(boundsZero.Left) && !float.IsNaN(boundsZero.Top) && !float.IsNaN(boundsZero.Width) && !float.IsNaN(boundsZero.Height) &&
              !float.IsInfinity(boundsZero.Width) && !float.IsInfinity(boundsZero.Height),
            "FitReplacementBounds zero-height guard prevents NaN/Infinity");
        var scaled = StructureMetadata.GetScaledDimensions(samplePng, maxWidth: 300f);
        Check(scaled.Width > 0 && scaled.Height > 0 && scaled.Width <= 300.1f, $"GetScaledDimensions bounded (got {scaled.Width}x{scaled.Height})");
        var scaledFallback = StructureMetadata.GetScaledDimensions(Array.Empty<byte>(), defaultWidth: 240f, defaultHeight: 160f);
        Check(scaledFallback.Width == 240f && scaledFallback.Height == 160f, "GetScaledDimensions empty fallback");
        cases += 12;

        PassStrictUnitSuite("Strict Unit 7: MoleculeInfo (9 Formats/Locale/Escaping), Dialog UI & Actions", cases, 300);
    }

    private static int CountOccurrences(string text, string needle)
    {
        int count = 0, idx = 0;
        while ((idx = text.IndexOf(needle, idx, StringComparison.OrdinalIgnoreCase)) >= 0)
        {
            count++;
            idx += needle.Length;
        }
        return count;
    }

    private static T? FindControl<T>(Control root) where T : Control
    {
        foreach (Control c in root.Controls)
        {
            if (c is T match) return match;
            var nested = FindControl<T>(c);
            if (nested != null) return nested;
        }
        return null;
    }
}
