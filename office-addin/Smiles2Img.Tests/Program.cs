using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;
using System.Xml.Linq;
using Smiles2Img.Tests.E2E;
using Smiles2Img.Tests.Unit;
using Smiles2Img.Tests.Unit.Strict;
using static Smiles2Img.Tests.TestAssert;
using Smiles2Img.Rendering;
using Smiles2Img.Network;
using Smiles2Img.UI;
using Smiles2Img.Office;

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

        (string Category, string Name, Action Run)[] unitGroups =
        [
            ("unit", "RdkitEngineUnitTests", RdkitEngineUnitTests.RunAll),
            ("unit", "RenderingUnitTests", RenderingUnitTests.RunAll),
            ("unit", "CheminformaticsUnitTests", CheminformaticsUnitTests.RunAll),
            ("unit", "RealSubstanceEdgeCaseTests", RealSubstanceEdgeCaseTests.RunAll),
            ("unit", "UiAndRibbonUnitTests", UiAndRibbonUnitTests.RunAll),
            ("unit", "NetworkPolicyUnitTests", NetworkPolicyUnitTests.RunAll),
            ("strict", "ExcelRenderingAndParsingStrictTests", ExcelRenderingAndParsingStrictTests.RunAll),
            ("strict", "ExcelCorePropertiesStrictTests", ExcelCorePropertiesStrictTests.RunAll),
            ("strict", "ExcelPhysicochemicalAnd3DStrictTests", ExcelPhysicochemicalAnd3DStrictTests.RunAll),
            ("strict", "ExcelSmartsAndSubstructureStrictTests", ExcelSmartsAndSubstructureStrictTests.RunAll),
            ("strict", "ExcelIdentifiersAndCatalogStrictTests", ExcelIdentifiersAndCatalogStrictTests.RunAll),
            ("strict", "ExcelFormulaRewriterAndUtilitiesStrictTests", ExcelFormulaRewriterAndUtilitiesStrictTests.RunAll),
            ("strict", "MoleculeInfoAndActionsStrictTests", MoleculeInfoAndActionsStrictTests.RunAll)
        ];

        (string Category, string Name, Action Run)[] e2eGroups =
        [
            ("e2e", "WebView2EditorE2ETests", WebView2EditorE2ETests.RunAll),
            ("e2e-office", "OfficeLiveE2ERunner", OfficeLiveE2ERunner.RunLiveOfficeSuite)
        ];

        bool MatchesFilter(string groupName) =>
            string.IsNullOrWhiteSpace(filter) ||
            groupName.IndexOf(filter!, StringComparison.OrdinalIgnoreCase) >= 0;

        if (listOnly)
        {
            foreach (var g in unitGroups.Concat(e2eGroups))
                Console.WriteLine($"[{g.Category}] {g.Name}");
            return 0;
        }

        var failures = new List<(string Name, Exception Error)>();
        void ExecuteGroup(string name, Action run)
        {
            try
            {
                run();
            }
            catch (Exception ex) when (continueOnError)
            {
                failures.Add((name, ex));
                Console.Error.WriteLine($"  [FAIL] {name}: {ex.Message}");
            }
        }

        try
        {
            ResetCounters();
            NativeIndigo.Initialize(AppDomain.CurrentDomain.BaseDirectory);
            Console.WriteLine($"func_SMILES2IMG Test Runner ({(Environment.Is64BitProcess ? "x64" : "x86")})" +
                (string.IsNullOrWhiteSpace(filter) ? "" : $" [filter: {filter}]"));

            if (runUnit)
            {
                var coreUnit = unitGroups.Where(g => g.Category == "unit" && MatchesFilter(g.Name)).ToList();
                if (coreUnit.Count > 0)
                {
                    PrintCategoryHeader("CATEGORY 1: UNIT TESTS (Rendering, Cheminformatics, Real Substances, UI & Ribbon XML)");
                    foreach (var g in coreUnit) ExecuteGroup(g.Name, g.Run);
                }

                var strictUnit = unitGroups.Where(g => g.Category == "strict" && MatchesFilter(g.Name)).ToList();
                if (strictUnit.Count > 0)
                {
                    PrintCategoryHeader("CATEGORY 1B: STRICT FUNCTIONAL-UNIT TESTS (>=300 Authoritative Cases / Unit)");
                    foreach (var g in strictUnit) ExecuteGroup(g.Name, g.Run);
                }
            }

            if (runWebViewE2E || runOfficeLiveE2E)
            {
                var selectedE2E = new List<(string Category, string Name, Action Run)>();
                if (runWebViewE2E && MatchesFilter(e2eGroups[0].Name)) selectedE2E.Add(e2eGroups[0]);
                if (runOfficeLiveE2E && MatchesFilter(e2eGroups[1].Name)) selectedE2E.Add(e2eGroups[1]);

                if (selectedE2E.Count > 0)
                {
                    PrintCategoryHeader("CATEGORY 2: END-TO-END (E2E) TESTS (WebView2 Editors & Live Office COM/XLL)");
                    foreach (var g in selectedE2E) ExecuteGroup(g.Name, g.Run);
                }
            }

            if (failures.Count > 0)
            {
                Console.Error.WriteLine();
                Console.Error.WriteLine($"[{failures.Count} TEST GROUP(S) FAILED | {PassedSuites} suite(s) passed]");
                foreach (var (name, err) in failures)
                    Console.Error.WriteLine($" - {name}: {err.Message}");
                return 1;
            }

            Console.WriteLine();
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

    internal static readonly HashSet<string> KnownInvalidImageMsos = new(StringComparer.OrdinalIgnoreCase)
    {
        "FormatBullet", "Key", "FontName", "ShapesGallery", "HighContrast",
        "TableCustom", "DocumentSummary", "SourceCodeInsert", "DrawingCanvasInsert", "ShapeFillColorPicker",
        "Tag", "InvertColors", "Dark", "NightMode"
    };

    internal static readonly HashSet<string> VerifiedValidOfficeImageMsos = new(StringComparer.OrdinalIgnoreCase)
    {
        "PensGallery",
        "TextBoxInsert",
        "SmartArtInsert",
        "SmartArtEditIn2D",
        "Insert3DModelFromFile",
        "Paste",
        "Copy",
        "SignatureLineInsert",
        "CopyPicture",
        "FileProperties",
        "FontSize",
        "Subscript",
        "Calculator",
        "FilePermission",
        "GetExternalDataFromWeb",
        "FileDocumentInspect",
        "TableInsert",
        "Bullets",
        "TableOfContentsGallery",
        "PictureRecolorGallery",
        "ColorMenu",
        "BlackAndWhiteGrayscale",
        "BlackAndWhiteLightGrayscale",
        "BlackAndWhiteBlack",
        "DatabaseQueryNew",
        "ImportTextFile",
        "FileSaveAs",
        "WatchWindow",
        "Info",
        "DesignMode",
        "EquationInsertNew",
        "FunctionWizard",
        "GroupTaskProperties",
        "PropertySheet"
    };

    internal static void ValidateRibbonXml(string xml, Type addInType, string appName)
    {
        Check(!string.IsNullOrWhiteSpace(xml), $"{appName} Ribbon XML is non-empty");
        var doc = XDocument.Parse(xml);
        Check(doc.Root != null, $"{appName} XML has root element");

        var onLoad = (string?)doc.Root!.Attribute("onLoad");
        if (!string.IsNullOrEmpty(onLoad))
        {
            var loadMethod = addInType.GetMethod(onLoad!, BindingFlags.Public | BindingFlags.Instance);
            Check(loadMethod != null && loadMethod!.GetParameters().Length == 1,
                $"{appName} onLoad callback '{onLoad}' must exist on {addInType.Name} with 1 parameter");
        }

        foreach (var el in doc.Descendants())
        {
            var action = (string?)el.Attribute("onAction");
            if (!string.IsNullOrEmpty(action))
            {
                var method = addInType.GetMethod(action!, BindingFlags.Public | BindingFlags.Instance);
                Check(method != null, $"{appName} onAction callback '{action}' must exist on {addInType.Name}");
                if (el.Name.LocalName == "toggleButton")
                {
                    var pars = method!.GetParameters();
                    Check(pars.Length == 2 && pars[1].ParameterType == typeof(bool),
                        $"{appName} toggleButton onAction '{action}' must take (IRibbonControl, bool)");
                }
                else
                {
                    Check(method!.GetParameters().Length == 1,
                        $"{appName} {el.Name.LocalName} onAction '{action}' must take 1 parameter");
                }
            }

            foreach (var (attrName, expectedRet) in new[]
            {
                ("getLabel", typeof(string)),
                ("getScreentip", typeof(string)),
                ("getSupertip", typeof(string)),
                ("getImageMso", typeof(string)),
                ("getImage", typeof(object)),
                ("getPressed", typeof(bool)),
                ("getEnabled", typeof(bool))
            })
            {
                var cb = (string?)el.Attribute(attrName);
                if (string.IsNullOrEmpty(cb)) continue;
                var m = addInType.GetMethod(cb!, BindingFlags.Public | BindingFlags.Instance);
                Check(m != null && m!.GetParameters().Length == 1 && m.ReturnType == expectedRet,
                    $"{appName} {attrName} callback '{cb}' must exist on {addInType.Name} returning {expectedRet.Name}");
            }

            Check(!(el.Attribute("imageMso") != null && el.Attribute("getImage") != null),
                $"{appName} control '{(string?)el.Attribute("id")}' must not specify both imageMso and getImage");

            if (el.Name.LocalName == "box")
            {
                foreach (var childBtn in el.Elements().Where(c => c.Name.LocalName == "button"))
                {
                    Check(childBtn.Attribute("size") == null,
                        $"{appName} <box> child button '{(string?)childBtn.Attribute("id")}' must not set 'size' attribute (CT_ButtonRegular schema rule)");
                }
            }
        }

        var allIds = doc.Descendants()
            .Select(e => (string?)e.Attribute("id"))
            .Where(id => !string.IsNullOrEmpty(id))
            .ToList();
        var duplicates = allIds.GroupBy(x => x).Where(g => g.Count() > 1).Select(g => g.Key).ToList();
        Check(duplicates.Count == 0, $"{appName} duplicate control IDs: {string.Join(", ", duplicates)}");

        var imageMsos = doc.Descendants()
            .Select(e => (string?)e.Attribute("imageMso"))
            .Where(img => !string.IsNullOrEmpty(img))
            .ToList();
        foreach (var img in imageMsos)
        {
            Check(!KnownInvalidImageMsos.Contains(img!), $"{appName} uses forbidden/invalid imageMso '{img}'");
            Check(VerifiedValidOfficeImageMsos.Contains(img!), $"{appName} uses unverified imageMso '{img}'. Please verify it is a valid Office button icon and add to VerifiedValidOfficeImageMsos in tests/Program.cs and AGENTS.md.");
        }
    }
}
