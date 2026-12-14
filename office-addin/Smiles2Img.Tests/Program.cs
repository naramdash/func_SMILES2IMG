using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using Smiles2Img.Tests.E2E;
using Smiles2Img.Tests.Unit;
using Smiles2Img.Tests.Unit.Strict;
using static Smiles2Img.Tests.TestAssert;
using Smiles2Img.Rendering;
using Smiles2Img.Network;
using Smiles2Img.UI;

namespace Smiles2Img.Tests;

internal static class Program
{
    [STAThread]
    private static int Main(string[] args)
    {
        if (args.Length > 0 && args[0] == "--capture-dialog")
        {
            NativeIndigo.Initialize(AppDomain.CurrentDomain.BaseDirectory);
            var info = CompoundInfoResolver.TryGetMoleculeInfo("C1C=CC=C1", resolvePubChem: true);
            using var dlg = new MoleculeInfoDialog(info!);
            dlg.Show();
            dlg.Refresh();
            Application.DoEvents();
            using var bmp = new Bitmap(dlg.Width, dlg.Height);
            dlg.DrawToBitmap(bmp, new Rectangle(0, 0, dlg.Width, dlg.Height));
            string outPath = args.Length > 1 ? args[1] : "dialog_capture.png";
            bmp.Save(outPath, System.Drawing.Imaging.ImageFormat.Png);
            Console.WriteLine("SAVED:" + outPath);
            return 0;
        }

        bool runUnit = true;
        bool runWebViewE2E = true;
        bool runOfficeLiveE2E = false;
        bool continueOnError = args.Any(a => string.Equals(a, "--continue-on-error", StringComparison.OrdinalIgnoreCase));
        bool listOnly = args.Any(a => string.Equals(a, "--list", StringComparison.OrdinalIgnoreCase));
        WebView2EditorE2ETests.UseLiveNetwork = args.Any(a => string.Equals(a, "--live-network", StringComparison.OrdinalIgnoreCase));
        string? filter = null;

        for (int i = 0; i < args.Length; i++)
        {
            if (string.Equals(args[i], "--filter", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length)
            {
                filter = args[i + 1];
            }
            else if (args[i].StartsWith("--filter=", StringComparison.OrdinalIgnoreCase))
            {
                filter = args[i].Substring("--filter=".Length);
            }
        }

        if (args.Any(a => string.Equals(a, "--unit", StringComparison.OrdinalIgnoreCase)))
        {
            runUnit = true;
            runWebViewE2E = false;
            runOfficeLiveE2E = false;
        }
        else if (args.Any(a => string.Equals(a, "--e2e", StringComparison.OrdinalIgnoreCase)))
        {
            runUnit = false;
            runWebViewE2E = true;
            runOfficeLiveE2E = false;
        }
        else if (args.Any(a => string.Equals(a, "--e2e-office", StringComparison.OrdinalIgnoreCase)))
        {
            runUnit = false;
            runWebViewE2E = false;
            runOfficeLiveE2E = true;
        }
        else if (args.Any(a => string.Equals(a, "--full", StringComparison.OrdinalIgnoreCase)))
        {
            runUnit = true;
            runWebViewE2E = true;
            runOfficeLiveE2E = true;
        }

        (string Category, string Name, Action[] Suites)[] unitGroups =
        [
            ("unit", nameof(RdkitEngineUnitTests), RdkitEngineUnitTests.Suites),
            ("unit", nameof(RenderingUnitTests), RenderingUnitTests.Suites),
            ("unit", nameof(CheminformaticsUnitTests), CheminformaticsUnitTests.Suites),
            ("unit", nameof(RealSubstanceEdgeCaseTests), RealSubstanceEdgeCaseTests.Suites),
            ("unit", nameof(UiAndRibbonUnitTests), UiAndRibbonUnitTests.Suites),
            ("unit", nameof(NetworkPolicyUnitTests), NetworkPolicyUnitTests.Suites),
            ("strict", nameof(ExcelRenderingAndParsingStrictTests), [ExcelRenderingAndParsingStrictTests.RunAll]),
            ("strict", nameof(ExcelCorePropertiesStrictTests), [ExcelCorePropertiesStrictTests.RunAll]),
            ("strict", nameof(ExcelPhysicochemicalAnd3DStrictTests), [ExcelPhysicochemicalAnd3DStrictTests.RunAll]),
            ("strict", nameof(ExcelSmartsAndSubstructureStrictTests), [ExcelSmartsAndSubstructureStrictTests.RunAll]),
            ("strict", nameof(ExcelIdentifiersAndCatalogStrictTests), [ExcelIdentifiersAndCatalogStrictTests.RunAll]),
            ("strict", nameof(ExcelFormulaRewriterAndUtilitiesStrictTests), [ExcelFormulaRewriterAndUtilitiesStrictTests.RunAll]),
            ("strict", nameof(MoleculeInfoAndActionsStrictTests), [MoleculeInfoAndActionsStrictTests.RunAll])
        ];

        (string Category, string Name, Action[] Suites)[] e2eGroups =
        [
            ("e2e", nameof(WebView2EditorE2ETests), WebView2EditorE2ETests.Suites),
            ("e2e-office", nameof(OfficeLiveE2ERunner), [OfficeLiveE2ERunner.RunLiveOfficeSuite])
        ];

        bool MatchesFilter(string name) =>
            string.IsNullOrWhiteSpace(filter) ||
            name.IndexOf(filter!, StringComparison.OrdinalIgnoreCase) >= 0;

        var groups = unitGroups.Concat(e2eGroups);
        var selected = (listOnly ? groups : groups.Where(g => g.Category switch
        {
            "e2e" => runWebViewE2E,
            "e2e-office" => runOfficeLiveE2E,
            _ => runUnit
        }))
            .Select(group => (group.Category, group.Name, Suites: group.Suites
                .Where(suite => MatchesFilter(group.Name) || MatchesFilter(suite.Method.Name)).ToArray()))
            .Where(group => group.Suites.Length > 0)
            .ToArray();

        if (selected.Length == 0)
        {
            Console.Error.WriteLine($"No test suites match filter '{filter}' in the selected mode.");
            return 1;
        }

        if (listOnly)
        {
            foreach (var group in selected)
            {
                Console.WriteLine($"[{group.Category}] {group.Name}");
                if (!string.IsNullOrWhiteSpace(filter))
                    foreach (var suite in group.Suites)
                        Console.WriteLine($"  {suite.Method.Name}");
            }
            return 0;
        }

        var failures = new List<string>();
        try
        {
            ResetCounters();
            NativeIndigo.Initialize(AppDomain.CurrentDomain.BaseDirectory);
            Console.WriteLine($"func_SMILES2IMG Test Runner ({(Environment.Is64BitProcess ? "x64" : "x86")})" +
                (string.IsNullOrWhiteSpace(filter) ? "" : $" [filter: {filter}]"));

            foreach (var category in selected.GroupBy(group => group.Category.StartsWith("e2e", StringComparison.Ordinal)
                         ? "e2e"
                         : group.Category))
            {
                PrintCategoryHeader(category.Key switch
                {
                    "unit" => "CATEGORY 1: UNIT TESTS (Rendering, Cheminformatics, Real Substances, UI & Ribbon XML)",
                    "strict" => "CATEGORY 1B: STRICT FUNCTIONAL-UNIT TESTS (>=300 Authoritative Cases / Unit)",
                    _ => "CATEGORY 2: END-TO-END (E2E) TESTS (WebView2 Editors & Live Office COM/XLL)"
                });

                foreach (var group in category)
                foreach (var suite in group.Suites)
                {
                    try
                    {
                        suite();
                    }
                    catch (Exception error)
                    {
                        var name = $"{group.Name}.{suite.Method.Name}";
                        Console.Error.WriteLine($"  [FAIL] {name}{Environment.NewLine}{error}");
                        if (!continueOnError)
                            return 1;
                        failures.Add(name);
                    }
                }
            }

            Console.WriteLine();
            if (failures.Count > 0)
            {
                Console.Error.WriteLine($"[{failures.Count} TEST METHOD(S) FAILED | {PassedSuites} suite(s) passed]");
                foreach (var failure in failures)
                    Console.Error.WriteLine($" - {failure}");
                return 1;
            }

            if (TotalVerifiedCases > 0)
                Console.WriteLine($"[ALL {PassedSuites} TEST SUITES PASSED SUCCESSFULLY ({TotalVerifiedCases} strict unit cases verified)]");
            else
                Console.WriteLine($"[ALL {PassedSuites} TEST SUITES PASSED SUCCESSFULLY]");
            return 0;
        }
        catch (Exception error)
        {
            Console.Error.WriteLine(error);
            return 1;
        }
    }
}
