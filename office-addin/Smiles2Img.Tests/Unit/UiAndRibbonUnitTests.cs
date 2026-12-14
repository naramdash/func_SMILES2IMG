using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Xml.Linq;
using ExcelDna.Integration.Extensibility;
using Smiles2Img;
using Smiles2Img.Excel;
using Smiles2Img.Network;
using Smiles2Img.PowerPoint;
using Smiles2Img.Word;
using static Smiles2Img.Tests.TestAssert;
using Smiles2Img.Rendering;
using Smiles2Img.Editors;
using Smiles2Img.UI;
using Smiles2Img.Office;
using Smiles2Img.Excel.Formulas;
using Smiles2Img.Excel.Editors;
using Smiles2Img.Excel.Ribbon;

namespace Smiles2Img.Tests.Unit;

internal static partial class UiAndRibbonUnitTests
{
    public static readonly Action[] Suites =
    [
        RunOfflineAssetExtractionTests,
        RunRibbonAndContextMenuXmlTests,
        RunStylePresetsFormulaRewriterTests,
        RunMouseDoubleClickHookFilterTests,
        RunWinFormsDialogsIconsAndClipboardTests,
        RunSemVerComparisonTests,
        RunShutdownLifecycleAndNativeLoaderTests,
    ];

    private static void RunOfflineAssetExtractionTests()
    {
        Check(ExcelStructureManager.IsLikelySmiles("c1ccccc1"), "ExcelStructureManager detects benzene SMILES");
        Check(ExcelStructureManager.IsLikelySmiles("CC(=O)Oc1ccccc1C(=O)O"), "ExcelStructureManager detects aspirin SMILES");
        Check(ExcelStructureManager.IsLikelySmiles("CCO"), "ExcelStructureManager detects CCO SMILES");
        Check(!ExcelStructureManager.IsLikelySmiles("12345"), "ExcelStructureManager rejects plain numbers");
        Check(!ExcelStructureManager.IsLikelySmiles("Hello world"), "ExcelStructureManager rejects plain text");
        Check(!ExcelStructureManager.IsLikelySmiles(""), "ExcelStructureManager rejects empty string");

        var fingerprint = KetcherAssetManager.GetBundleFingerprint();
        Check(!string.IsNullOrWhiteSpace(fingerprint) && fingerprint.Contains("-"), "Ketcher bundle fingerprint is generated");
        var ketcherFolder = KetcherAssetManager.EnsureKetcherFolder();
        Check(Directory.Exists(ketcherFolder), "Ketcher folder exists");
        Check(File.Exists(Path.Combine(ketcherFolder, "index.html")), "Ketcher index.html exists");
        var indexContent = File.ReadAllText(Path.Combine(ketcherFolder, "index.html"));
        Check(indexContent.Contains("getCanvasSvg"), "Ketcher index.html includes getCanvasSvg");
        Check(indexContent.Contains("calculateCanvasBBox"), "Ketcher index.html includes calculateCanvasBBox");
        Check(indexContent.Contains("toggleBackground"), "Ketcher index.html includes toggleBackground");

        var molstarFp = MolstarAssetManager.GetBundleFingerprint();
        Check(!string.IsNullOrWhiteSpace(molstarFp) && molstarFp.Contains("-"), "Molstar bundle fingerprint is generated");
        var molstarFolder = MolstarAssetManager.EnsureMolstarFolder();
        Check(Directory.Exists(molstarFolder) && File.Exists(Path.Combine(molstarFolder, "index.html")), "Molstar offline bundle extracted cleanly");
        var molstarHtml = File.ReadAllText(Path.Combine(molstarFolder, "index.html"));
        Check(molstarHtml.Contains("setOnlinePolicy") && molstarHtml.Contains("offline-banner") && molstarHtml.Contains("notifyExternalRequestBlocked"),
            "Molstar index.html includes offline banner and live setOnlinePolicy/firewall hooks");
        Check(molstarHtml.Contains("layoutIsExpanded: false") && molstarHtml.Contains("#app .msp-plugin .msp-layout-expanded") && molstarHtml.Contains("id=\"workspace\""),
            "Molstar index.html keeps Mol* viewport strictly below #toolbar and #offline-banner without fixed top:0 overlap");

        PassSuite("Unit: Ketcher & Mol* Offline Bundle Extraction & SHA-256 Fingerprints");
    }

    private static void RunRibbonAndContextMenuXmlTests()
    {
        var excelRibbon = new SmilesRibbon();
        Check(excelRibbon.FriendlyName == "func_SMILES2IMG (Ribbon UI)",
            $"Excel ribbon FriendlyName unified: {excelRibbon.FriendlyName}");
        Check(!string.IsNullOrWhiteSpace(excelRibbon.Description) && excelRibbon.Description.Contains("Excel"),
            $"Excel ribbon Description populated: {excelRibbon.Description}");
        var excelXml = excelRibbon.GetCustomUI("");
        ValidateRibbonXml(excelXml, typeof(SmilesRibbon), "Excel");
        var excelDoc = XDocument.Parse(excelXml);
        Check(excelDoc.Descendants().Any(e => (string?)e.Attribute("id") == "menuContextExcelCell" &&
                                              (string?)e.Attribute("insertAfterMso") == "PasteGalleryMini"),
            "Excel ContextMenuCell contains menuContextExcelCell anchored after PasteGalleryMini");
        Check(excelDoc.Descendants().Any(e => (string?)e.Attribute("id") == "menuContextExcelList" &&
                                              (string?)e.Attribute("insertAfterMso") == "PasteGalleryMini"),
            "Excel ContextMenuListRange contains menuContextExcelList anchored after PasteGalleryMini");
        static void AssertContextMenuSubmenuBeforeCut(XDocument doc, string host, string idMso, string menuId) =>
            Check(doc.Descendants().Any(e => (string?)e.Attribute("idMso") == idMso &&
                                             e.Elements().Any(m => m.Name.LocalName == "menu" &&
                                                                   (string?)m.Attribute("id") == menuId &&
                                                                   (string?)m.Attribute("insertBeforeMso") == "Cut")),
                $"{host} {idMso} wraps items inside {menuId} anchored before Cut");

        AssertContextMenuSubmenuBeforeCut(excelDoc, "Excel", "ContextMenuPicture", "menuContextExcelPicture");
        AssertContextMenuSubmenuBeforeCut(excelDoc, "Excel", "ContextMenuShape", "menuContextExcelShape");
        Check(!excelDoc.Descendants().Any(e => (string?)e.Attribute("id") == "btnInsertKetMolecule" ||
                                               (string?)e.Attribute("onAction") == "OnInsertKetMolecule" ||
                                               ((string?)e.Attribute("label") ?? "").Contains("KET2IMG")),
            "Excel ribbon and context menus no longer expose Insert / Edit (KET) or KET2IMG");
        Check(!excelDoc.Descendants().Any(e => (string?)e.Attribute("id") == "btnInsertInchiMolecule" ||
                                               (string?)e.Attribute("onAction") == "OnInsertInchiMolecule" ||
                                               ((string?)e.Attribute("label") ?? "").Contains("INCHI2IMG")),
            "Excel ribbon and context menus no longer expose Insert / Edit (InChI) or INCHI2IMG");
        Check(!excelDoc.Descendants().Any(e => (string?)e.Attribute("id") == "btnImportSdf" ||
                                               (string?)e.Attribute("onAction") == "OnImportSdf" ||
                                               (string?)e.Attribute("id") == "btnExportSdf" ||
                                               (string?)e.Attribute("onAction") == "OnExportSdf"),
            "Excel ribbon no longer exposes Import/Export SDF actions");
        Check(!excelDoc.Descendants().Any(e => (string?)e.Attribute("id") == "splitExcelInsertStructure"),
            "Excel Insert Structure no longer hides In-cell/Float behind a splitButton dropdown");
        Check(excelDoc.Descendants().Any(e => e.Name.LocalName == "group" &&
                                              (string?)e.Attribute("id") == "grpInsertMolecules" &&
                                              e.Elements().Any(c => c.Name.LocalName == "button" &&
                                                                    (string?)c.Attribute("id") == "btnInsertCellFormula" &&
                                                                    (string?)c.Attribute("label") == "Insert / Edit In-cell" &&
                                                                    (string?)c.Attribute("size") == "large" &&
                                                                    (string?)c.Attribute("onAction") == "OnInsertCellFormula" &&
                                                                    (string?)c.Attribute("tag") == "struct-incell-32" &&
                                                                    (string?)c.Attribute("getImage") == "GetStructureRibbonImage" &&
                                                                    c.Attribute("imageMso") == null) &&
                                              e.Elements().Any(f => f.Name.LocalName == "button" &&
                                                                    (string?)f.Attribute("id") == "btnInsertFloating2D" &&
                                                                    (string?)f.Attribute("label") == "Insert / Edit Float" &&
                                                                    (string?)f.Attribute("size") == "large" &&
                                                                    (string?)f.Attribute("onAction") == "OnInsertFloating2D" &&
                                                                    (string?)f.Attribute("tag") == "struct-float-32" &&
                                                                    (string?)f.Attribute("getImage") == "GetStructureRibbonImage" &&
                                                                    f.Attribute("imageMso") == null)),
            "Excel Insert Structure exposes standalone top-level Insert / Edit In-cell and Insert / Edit Float large buttons with custom vector icons");
        Check(excelDoc.Descendants().Any(e => (string?)e.Attribute("id") == "menuContextExcelCell" &&
                                              (string?)e.Attribute("tag") == "struct-menu-16" &&
                                              (string?)e.Attribute("getImage") == "GetStructureRibbonImage" &&
                                              e.Elements().Any(b => (string?)b.Attribute("label") == "Insert / Edit In-cell..." &&
                                                                    (string?)b.Attribute("onAction") == "OnInsertCellFormula" &&
                                                                    (string?)b.Attribute("tag") == "struct-incell-16" &&
                                                                    (string?)b.Attribute("getImage") == "GetStructureRibbonImage") &&
                                              e.Elements().Any(b => (string?)b.Attribute("label") == "Insert / Edit Float..." &&
                                                                    (string?)b.Attribute("onAction") == "OnInsertFloating2D" &&
                                                                    (string?)b.Attribute("tag") == "struct-float-16" &&
                                                                    (string?)b.Attribute("getImage") == "GetStructureRibbonImage")),
            "Excel ContextMenuCell exposes unified custom vector icons for Chemical Structure, Insert / Edit In-cell..., and Insert / Edit Float...");
        Check(excelDoc.Descendants().Any(e => (string?)e.Attribute("id") == "menuContextExcelList" &&
                                              (string?)e.Attribute("tag") == "struct-menu-16" &&
                                              (string?)e.Attribute("getImage") == "GetStructureRibbonImage" &&
                                              e.Elements().Any(b => (string?)b.Attribute("label") == "Insert / Edit In-cell..." &&
                                                                    (string?)b.Attribute("onAction") == "OnInsertCellFormula" &&
                                                                    (string?)b.Attribute("tag") == "struct-incell-16" &&
                                                                    (string?)b.Attribute("getImage") == "GetStructureRibbonImage") &&
                                              e.Elements().Any(b => (string?)b.Attribute("label") == "Insert / Edit Float..." &&
                                                                    (string?)b.Attribute("onAction") == "OnInsertFloating2D" &&
                                                                    (string?)b.Attribute("tag") == "struct-float-16" &&
                                                                    (string?)b.Attribute("getImage") == "GetStructureRibbonImage")),
            "Excel ContextMenuListRange exposes unified custom vector icons for Chemical Structure, Insert / Edit In-cell..., and Insert / Edit Float...");
        var cellFormulaCmd = typeof(ExcelStructureManager).GetMethod(nameof(ExcelStructureManager.OpenCellFormulaKetcherCommand), BindingFlags.Public | BindingFlags.Static);
        Check(cellFormulaCmd != null && cellFormulaCmd.GetCustomAttribute<ExcelDna.Integration.ExcelCommandAttribute>() != null,
            "ExcelStructureManager.OpenCellFormulaKetcherCommand is registered with [ExcelCommand]");
        var floatingCmd = typeof(ExcelStructureManager).GetMethod(nameof(ExcelStructureManager.OpenFloating2DKetcherCommand), BindingFlags.Public | BindingFlags.Static);
        Check(floatingCmd != null && floatingCmd.GetCustomAttribute<ExcelDna.Integration.ExcelCommandAttribute>() != null,
            "ExcelStructureManager.OpenFloating2DKetcherCommand is registered with [ExcelCommand]");
        Check(excelDoc.Descendants().Any(e => e.Name.LocalName == "menu" &&
                                              (string?)e.Attribute("id") == "menuDiagnostics" &&
                                              e.Elements().Any(b => (string?)b.Attribute("onAction") == "OnShowDiagnostics") &&
                                              e.Elements().Any(b => (string?)b.Attribute("onAction") == "OnResetImageCache")),
            "Excel Diagnostics menu exposes Show Diagnostics Log and Reset & Rebuild Image Cache");

        var wordAddIn = new WordAddIn();
        var wordXml = wordAddIn.GetCustomUI("");
        ValidateRibbonXml(wordXml, typeof(WordAddIn), "Word");
        var wordDoc = XDocument.Parse(wordXml);
        Check(wordDoc.Descendants().Any(e => (string?)e.Attribute("id") == "menuContextWordText" &&
                                             (string?)e.Attribute("insertAfterMso") == "PasteGalleryMini"),
            "Word ContextMenuText contains menuContextWordText anchored after PasteGalleryMini");
        AssertContextMenuSubmenuBeforeCut(wordDoc, "Word", "ContextMenuInlinePicture", "menuContextWordInline");
        AssertContextMenuSubmenuBeforeCut(wordDoc, "Word", "ContextMenuPicture", "menuContextWordPicture");
        AssertContextMenuSubmenuBeforeCut(wordDoc, "Word", "ContextMenuShape", "menuContextWordShape");

        var pptAddIn = new PowerPointAddIn();
        var pptXml = pptAddIn.GetCustomUI("");
        ValidateRibbonXml(pptXml, typeof(PowerPointAddIn), "PowerPoint");
        var pptDoc = XDocument.Parse(pptXml);
        Check(pptDoc.Descendants().Any(e => (string?)e.Attribute("id") == "menuContextPptFrame" &&
                                            (string?)e.Attribute("insertAfterMso") == "PasteGalleryMini"),
            "PowerPoint ContextMenuFrame contains menuContextPptFrame anchored after PasteGalleryMini");
        Check(pptDoc.Descendants().Any(e => (string?)e.Attribute("id") == "menuContextPptText" &&
                                            (string?)e.Attribute("insertAfterMso") == "PasteGalleryMini"),
            "PowerPoint ContextMenuText contains menuContextPptText anchored after PasteGalleryMini");
        Check(pptDoc.Descendants().Any(e => (string?)e.Attribute("id") == "menuContextPptTable" &&
                                            (string?)e.Attribute("insertAfterMso") == "PasteGalleryMini"),
            "PowerPoint ContextMenuTable contains menuContextPptTable anchored after PasteGalleryMini");
        AssertContextMenuSubmenuBeforeCut(pptDoc, "PowerPoint", "ContextMenuPicture", "menuContextPptPicture");
        AssertContextMenuSubmenuBeforeCut(pptDoc, "PowerPoint", "ContextMenuShape", "menuContextPptShape");

        foreach (var (hostName, doc) in new[] { ("Excel", excelDoc), ("Word", wordDoc), ("PowerPoint", pptDoc) })
        {
            var insertGroup = doc.Descendants().FirstOrDefault(e => e.Name.LocalName == "group" && (string?)e.Attribute("id") == "grpInsertMolecules");
            if (hostName == "Excel")
            {
                Check(insertGroup != null &&
                      insertGroup.Elements().Count() == 4 &&
                      insertGroup.Elements().Any(b => b.Name.LocalName == "button" &&
                                                      (string?)b.Attribute("label") == "Insert / Edit In-cell" &&
                                                      (string?)b.Attribute("onAction") == "OnInsertCellFormula") &&
                      insertGroup.Elements().Any(b => b.Name.LocalName == "button" &&
                                                      (string?)b.Attribute("label") == "Insert / Edit Float" &&
                                                      (string?)b.Attribute("onAction") == "OnInsertFloating2D") &&
                      insertGroup.Elements().Any(b => (string?)b.Attribute("label") == "3D Structure (Mol*)" && (string?)b.Attribute("onAction") == "OnInsertMolstar") &&
                      insertGroup.Elements().Any(b => (string?)b.Attribute("label") == "Paste Structure" && (string?)b.Attribute("onAction") == "OnPasteStructure"),
                    "Excel: Insert Structure group exposes 4 direct controls (Insert / Edit In-cell, Insert / Edit Float, 3D Structure (Mol*), Paste Structure)");
            }
            else
            {
                Check(insertGroup != null &&
                      insertGroup.Elements().Count() == 3 &&
                      insertGroup.Elements().Any(b => b.Name.LocalName == "button" &&
                                                      (string?)b.Attribute("label") == "Insert / Edit Structure" &&
                                                      (string?)b.Attribute("onAction") == "OnInsertMolecule" &&
                                                      (string?)b.Attribute("tag") == "struct-float-32" &&
                                                      (string?)b.Attribute("getImage") == "GetStructureRibbonImage" &&
                                                      b.Attribute("imageMso") == null) &&
                      insertGroup.Elements().Any(b => (string?)b.Attribute("label") == "3D Structure (Mol*)" && (string?)b.Attribute("onAction") == "OnInsertMolstar") &&
                      insertGroup.Elements().Any(b => (string?)b.Attribute("label") == "Paste Structure" && (string?)b.Attribute("onAction") == "OnPasteStructure"),
                    $"{hostName}: Insert Structure group is unified to exact 3 controls with custom Float 2D structure icon");
            }
            Check(doc.Descendants().Any(e => e.Name.LocalName == "splitButton" &&
                                             (string?)e.Attribute("size") == "large" &&
                                             e.Elements().Any(b => b.Name.LocalName == "button" &&
                                                                   (string?)b.Attribute("label") == "Copy SMILES" &&
                                                                   (string?)b.Attribute("onAction") == "OnCopySmiles" &&
                                                                   (string?)b.Attribute("imageMso") == "Copy") &&
                                             e.Elements().Any(m => m.Name.LocalName == "menu" &&
                                                                   m.Elements().Any(i => (string?)i.Attribute("onAction") == "OnCopyInchi" && (string?)i.Attribute("imageMso") == "SignatureLineInsert") &&
                                                                   m.Elements().Any(k => (string?)k.Attribute("onAction") == "OnCopyInchiKey" && (string?)k.Attribute("imageMso") == "FilePermission"))),
                $"{hostName}: Structure Tools exposes Copy SMILES <splitButton> with Copy InChI and Copy InChIKey dropdown items");
            Check(!doc.Descendants().Any(e => e.Name.LocalName == "button" && (string?)e.Attribute("id") == "btnCopyInchi"),
                $"{hostName}: standalone top-level Copy InChI button removed in favor of Copy SMILES dropdown");
            Check(doc.Descendants().Any(e => e.Name.LocalName == "splitButton" &&
                                             (string?)e.Attribute("size") == "large" &&
                                             e.Elements().Any(b => b.Name.LocalName == "button" &&
                                                                   (string?)b.Attribute("label") == "Copy SVG" &&
                                                                   (string?)b.Attribute("onAction") == "OnCopySvg" &&
                                                                   (string?)b.Attribute("imageMso") == "CopyPicture") &&
                                             e.Elements().Any(m => m.Name.LocalName == "menu" &&
                                                                   m.Elements().Any(c => (string?)c.Attribute("onAction") == "OnCopyCdxml" && (string?)c.Attribute("imageMso") == "Copy") &&
                                                                   m.Elements().Any(k => (string?)k.Attribute("onAction") == "OnCopyKet" && (string?)k.Attribute("imageMso") == "SmartArtEditIn2D"))),
                $"{hostName}: Structure Tools exposes Copy SVG <splitButton> with Copy CDXML and Copy KET (SmartArtEditIn2D) dropdown items");
            Check(!doc.Descendants().Any(e => e.Name.LocalName == "button" && (string?)e.Attribute("id") == "btnCopyKet"),
                $"{hostName}: standalone top-level Copy KET button removed in favor of Copy SVG dropdown");
            Check(doc.Descendants().Any(e => e.Name.LocalName == "toggleButton" &&
                                             (string?)e.Attribute("id") == RibbonXmlBuilder.OnlineLookupToggleId &&
                                             (string?)e.Attribute("onAction") == "OnToggleOnlineLookup" &&
                                             (string?)e.Attribute("getPressed") == "GetOnlineLookupPressed" &&
                                             (string?)e.Attribute("getEnabled") == "GetOnlineLookupEnabled" &&
                                             (string?)e.Attribute("imageMso") == "GetExternalDataFromWeb"),
                $"{hostName}: Online Lookup <toggleButton> with verified GetExternalDataFromWeb imageMso is present");
            Check(doc.Descendants().Any(e => e.Name.LocalName == "button" &&
                                             (string?)e.Attribute("onAction") == "OnOpenDocs" &&
                                             (string?)e.Attribute("label") == "Online Docs" &&
                                             (string?)e.Attribute("imageMso") == "TableOfContentsGallery"),
                $"{hostName}: Online Docs button is present in About group");
            Check(doc.Descendants().Any(e => e.Name.LocalName == "button" &&
                                             (string?)e.Attribute("onAction") == "OnAbout" &&
                                             (string?)e.Attribute("label") == "About func_SMILES2IMG"),
                $"{hostName}: About button label is 'About func_SMILES2IMG'");
            Check(!doc.Descendants().Any(e => (string?)e.Attribute("label") == "About SMILES"),
                $"{hostName}: no ribbon element uses prohibited 'About SMILES' label");
            var stylesGroup = doc.Descendants().FirstOrDefault(e => e.Name.LocalName == "group" &&
                                                                    (string?)e.Attribute("id") == "grpStyles" &&
                                                                    (string?)e.Attribute("label") == "Styles");
            Check(stylesGroup != null, $"{hostName}: exposes dedicated 'Styles' ribbon group (id=grpStyles)");
            var stylesCols = stylesGroup!.Elements().Where(e => e.Name.LocalName == "box" && (string?)e.Attribute("boxStyle") == "vertical").ToList();
            var presetButtons = stylesCols.SelectMany(c => c.Elements().Where(b => b.Name.LocalName == "button")).ToList();
            Check(stylesGroup.Elements().Any(b => b.Name.LocalName == "button" &&
                                                  (string?)b.Attribute("label") == "Customize Style" &&
                                                  (string?)b.Attribute("size") == "large" &&
                                                  (string?)b.Attribute("onAction") == "OnOpenStyleEditor" &&
                                                  (string?)b.Attribute("tag") == "style-customize-32" &&
                                                  (string?)b.Attribute("getImage") == "GetStructureRibbonImage" &&
                                                  b.Attribute("imageMso") == null) &&
                  stylesCols.Count == 3 &&
                  stylesCols.All(c => c.Elements().Count(b => b.Name.LocalName == "button") == 3) &&
                  presetButtons.Count == 9 &&
                  presetButtons.All(b => (string?)b.Attribute("showLabel") == "false" &&
                                         b.Attribute("size") == null &&
                                         (string?)b.Attribute("getImage") == "GetStylePresetImage" &&
                                         !string.IsNullOrWhiteSpace((string?)b.Attribute("tag")) &&
                                         !string.IsNullOrWhiteSpace((string?)b.Attribute("screentip")) &&
                                         !string.IsNullOrWhiteSpace((string?)b.Attribute("supertip"))) &&
                  presetButtons.Any(i => (string?)i.Attribute("onAction") == "OnStylePresetStandard") &&
                  presetButtons.Any(i => (string?)i.Attribute("onAction") == "OnStylePresetAcs") &&
                  presetButtons.Any(i => (string?)i.Attribute("onAction") == "OnStylePresetAcsColor") &&
                  presetButtons.Any(i => (string?)i.Attribute("onAction") == "OnStylePresetPatent") &&
                  presetButtons.Any(i => (string?)i.Attribute("onAction") == "OnStylePresetTextbook") &&
                  presetButtons.Any(i => (string?)i.Attribute("onAction") == "OnStylePresetExpanded") &&
                  presetButtons.Any(i => (string?)i.Attribute("onAction") == "OnStylePresetSlide") &&
                  presetButtons.Any(i => (string?)i.Attribute("onAction") == "OnStylePresetDarkMono") &&
                  presetButtons.Any(i => (string?)i.Attribute("onAction") == "OnStylePresetDark"),
                $"{hostName}: Styles group exposes large 'Customize Style' button + 3x3 icon-only grid of all 9 quick presets");
            var structureToolsGroup = doc.Descendants().FirstOrDefault(e => e.Name.LocalName == "group" && (string?)e.Attribute("id") == "grpStructureTools");
            Check(structureToolsGroup != null &&
                  !structureToolsGroup.Descendants().Any(e => (string?)e.Attribute("onAction") == "OnOpenStyleEditor" ||
                                                              (string?)e.Attribute("label") == "Style Presets"),
                $"{hostName}: Structure Tools no longer duplicates Style Presets after moving to dedicated Styles group");
            Check(!doc.Descendants().Any(e => (string?)e.Attribute("label") == "Batch Style"),
                $"{hostName}: no ribbon element uses legacy 'Batch Style' label");

            var contextMenus = doc.Descendants().Where(e => e.Name.LocalName == "contextMenu").ToList();
            Check(contextMenus.Count > 0, $"{hostName}: has <contextMenu> entries");
            foreach (var cm in contextMenus)
            {
                var idMso = (string?)cm.Attribute("idMso") ?? "(unknown)";
                var directButtons = cm.Elements().Where(e => e.Name.LocalName == "button").ToList();
                Check(directButtons.Count == 0,
                    $"{hostName} {idMso}: no flattened top-level <button> items directly inside <contextMenu>");
                Check(cm.Elements().Any(e => e.Name.LocalName == "menu" &&
                                             (string?)e.Attribute("label") == "Chemical Structure" &&
                                             (string?)e.Attribute("tag") == "struct-menu-16" &&
                                             (string?)e.Attribute("getImage") == "GetStructureRibbonImage" &&
                                             e.Attribute("imageMso") == null),
                    $"{hostName} {idMso}: exposes a top-level 'Chemical Structure' flyout <menu> with custom benzene icon");
                if (idMso != "ContextMenuFrame")
                {
                    Check(cm.Descendants().Any(b => b.Name.LocalName == "button" &&
                                                    (string?)b.Attribute("label") == "Edit Style..." &&
                                                    (string?)b.Attribute("onAction") == "OnOpenStyleEditor" &&
                                                    (string?)b.Attribute("tag") == "style-customize-16" &&
                                                    (string?)b.Attribute("getImage") == "GetStructureRibbonImage" &&
                                                    b.Attribute("imageMso") == null),
                        $"{hostName} {idMso}: exposes 'Edit Style...' action inside Chemical Structure context menu with custom icon");
                    Check(cm.Descendants().Any(b => b.Name.LocalName == "button" &&
                                                    (string?)b.Attribute("onAction") == "OnCopyKet" &&
                                                    (string?)b.Attribute("imageMso") == "SmartArtEditIn2D"),
                        $"{hostName} {idMso}: exposes 'Copy Canvas Data (KET)' with polished SmartArtEditIn2D icon");
                }
                if (idMso != "ContextMenuCell" && idMso != "ContextMenuListRange")
                {
                    Check(cm.Descendants().Any(b => b.Name.LocalName == "button" &&
                                                    (string?)b.Attribute("label") == "Insert / Edit Structure..." &&
                                                    (string?)b.Attribute("onAction") == "OnInsertMolecule" &&
                                                    (string?)b.Attribute("tag") == "struct-float-16" &&
                                                    (string?)b.Attribute("getImage") == "GetStructureRibbonImage"),
                        $"{hostName} {idMso}: exposes 'Insert / Edit Structure...' with unified custom Float 2D icon");
                }
            }
        }

        var excelGroups = excelDoc.Descendants().Where(e => e.Name.LocalName == "group").Select(e => (string?)e.Attribute("label")).ToList();
        Check(excelGroups.SequenceEqual(new[] { "Insert Structure", "Styles", "Structure Tools", "Network", "Diagnostics", "About" }),
            "Excel ribbon group order must be Insert Structure -> Styles -> Structure Tools -> Network -> Diagnostics -> About, got: " + string.Join(" -> ", excelGroups));
        var wordGroups = wordDoc.Descendants().Where(e => e.Name.LocalName == "group").Select(e => (string?)e.Attribute("label")).ToList();
        Check(wordGroups.SequenceEqual(new[] { "Insert Structure", "Styles", "Structure Tools", "Network", "About" }),
            "Word ribbon group order must be Insert Structure -> Styles -> Structure Tools -> Network -> About, got: " + string.Join(" -> ", wordGroups));
        var pptGroups = pptDoc.Descendants().Where(e => e.Name.LocalName == "group").Select(e => (string?)e.Attribute("label")).ToList();
        Check(pptGroups.SequenceEqual(new[] { "Insert Structure", "Styles", "Structure Tools", "Network", "About" }),
            "PowerPoint ribbon group order must be Insert Structure -> Styles -> Structure Tools -> Network -> About, got: " + string.Join(" -> ", pptGroups));

        var embeddedStyleIconCount = typeof(UiIcons).Assembly
            .GetManifestResourceNames()
            .Count(n => n.StartsWith("Smiles2Img.StyleIcons.", StringComparison.Ordinal) && n.EndsWith(".png", StringComparison.OrdinalIgnoreCase));
        Check(embeddedStyleIconCount == 43,
            $"Smiles2Img.Core embeds all 43 multi-DPI Styles group PNG resources (actual={embeddedStyleIconCount})");

        // Verify all 9 custom preset ribbon bitmaps and COM IPictureDisp wrappers
        var presetSpecs = new (string Tag, StylePresetId Expected)[]
        {
            ("standard", StylePresetId.Default),
            ("acs", StylePresetId.Acs),
            ("acs-color", StylePresetId.AcsColor),
            ("patent", StylePresetId.Patent),
            ("textbook", StylePresetId.Textbook),
            ("expanded", StylePresetId.Expanded),
            ("slide", StylePresetId.Slide),
            ("dark", StylePresetId.Dark),
            ("dark-mono", StylePresetId.DarkMono)
        };
        var iconSignatures = new System.Collections.Generic.HashSet<string>();
        foreach (var (tag, expected) in presetSpecs)
        {
            Check(Smiles2Img.Office.Com.RibbonPictureHelper.TryResolveStylePresetId(tag, null, out var resolved) && resolved == expected,
                $"RibbonPictureHelper resolves tag '{tag}' -> {expected}");
            using var bmp16 = UiIcons.CreateStylePresetRibbonBitmap(expected, 16);
            using var bmp24 = UiIcons.CreateStylePresetRibbonBitmap(expected, 24);
            Check(bmp16.Width == 16 && bmp16.Height == 16 && bmp24.Width == 24 && bmp24.Height == 24,
                $"Style preset icon '{tag}' renders exact requested dimensions (16px & 24px)");
            Check(bmp24.GetPixel(0, 0).A == 0,
                $"Style preset icon '{tag}' preserves transparent outer corner for rounded card rendering");
            using var ms = new MemoryStream();
            bmp24.Save(ms, System.Drawing.Imaging.ImageFormat.Png);
            iconSignatures.Add(Convert.ToBase64String(ms.ToArray()));
            var picDisp = Smiles2Img.Office.Com.RibbonPictureHelper.GetStylePresetPicture(tag, null);
            Check(picDisp != null && System.Runtime.InteropServices.Marshal.IsComObject(picDisp),
                $"RibbonPictureHelper returns valid COM IPictureDisp for style preset '{tag}'");
            if (picDisp != null && System.Runtime.InteropServices.Marshal.IsComObject(picDisp))
                System.Runtime.InteropServices.Marshal.ReleaseComObject(picDisp);
        }
        Check(iconSignatures.Count == 9, $"All 9 style preset ribbon icons are visually distinct (unique={iconSignatures.Count})");

        // Verify unified custom structure ribbon & context-menu vector icons (In-cell, Float/Structure, Chemical Structure menu)
        var structureSpecs = new (string Tag, UiIcons.StructureRibbonIconKind ExpectedKind, int ExpectedSize)[]
        {
            ("style-customize-32", UiIcons.StructureRibbonIconKind.StyleCustomize, 32),
            ("style-customize-16", UiIcons.StructureRibbonIconKind.StyleCustomize, 16),
            ("struct-incell-32", UiIcons.StructureRibbonIconKind.InCell, 32),
            ("struct-incell-16", UiIcons.StructureRibbonIconKind.InCell, 16),
            ("struct-float-32", UiIcons.StructureRibbonIconKind.Float2D, 32),
            ("struct-float-16", UiIcons.StructureRibbonIconKind.Float2D, 16),
            ("struct-menu-16", UiIcons.StructureRibbonIconKind.ChemicalMenu, 16)
        };
        var structureSigs = new System.Collections.Generic.HashSet<string>();
        foreach (var (tag, expectedKind, expectedSize) in structureSpecs)
        {
            Check(Smiles2Img.Office.Com.RibbonPictureHelper.TryResolveStructureRibbonIcon(tag, null, out var kind, out int sz) &&
                  kind == expectedKind && sz == expectedSize,
                $"RibbonPictureHelper resolves structure tag '{tag}' -> {expectedKind} ({expectedSize}px)");
            using var bmp = UiIcons.CreateStructureRibbonBitmap(expectedKind, expectedSize);
            Check(bmp.Width == expectedSize && bmp.Height == expectedSize,
                $"Structure ribbon icon '{tag}' renders exact requested size {expectedSize}x{expectedSize}");
            Check(bmp.GetPixel(0, 0).A == 0,
                $"Structure ribbon icon '{tag}' preserves transparent outer corner");
            using var ms = new MemoryStream();
            bmp.Save(ms, System.Drawing.Imaging.ImageFormat.Png);
            structureSigs.Add(Convert.ToBase64String(ms.ToArray()));
            var picDisp = Smiles2Img.Office.Com.RibbonPictureHelper.GetStructureRibbonPicture(tag, null);
            Check(picDisp != null && System.Runtime.InteropServices.Marshal.IsComObject(picDisp),
                $"RibbonPictureHelper returns valid COM IPictureDisp for structure icon '{tag}'");
            if (picDisp != null && System.Runtime.InteropServices.Marshal.IsComObject(picDisp))
                System.Runtime.InteropServices.Marshal.ReleaseComObject(picDisp);
        }
        Check(structureSigs.Count == 7, $"All 7 structure/style ribbon & context icon variants are visually distinct (unique={structureSigs.Count})");

        PassSuite("Unit: Excel, Word & PowerPoint Ribbon/ContextMenu XML & VerifiedValidOfficeImageMsos");
    }

    private static void RunStylePresetsFormulaRewriterTests()
    {
        Check(ExcelFormulaRewriter.TryRewriteImageStyle("=SMILES2IMG(A2)", "theme=bw", out var r1) == FormulaRewriteStatus.Updated &&
              r1 == "=SMILES2IMG(A2, \"theme=bw\")",
            "Rewrites basic SMILES2IMG formula to theme=bw cleanly: " + r1);

        Check(ExcelFormulaRewriter.TryRewriteImageStyle("=SMILES2IMG(A2, \"theme=bw\")", "", out var r1Default) == FormulaRewriteStatus.Updated &&
              r1Default == "=SMILES2IMG(A2)",
            "Standard Color omits default style argument cleanly: " + r1Default);

        Check(ExcelFormulaRewriter.TryRewriteImageStyle("=SMILES2IMG(A2, \"bg=white rot=90\")", "theme=bw", out var r2) == FormulaRewriteStatus.Updated &&
              r2 == "=SMILES2IMG(A2, \"theme=bw rot=90\")",
            "Preserves rot=90 token inside style: " + r2);

        Check(ExcelFormulaRewriter.TryRewriteImageStyle("=SMILES2IMG(A2, \"bg=white theme=bw label=num,stereo rot=180\", \"[N,O]\")", "theme=dark", out var r3) == FormulaRewriteStatus.Updated &&
              r3 == "=SMILES2IMG(A2, \"theme=dark label=num,stereo rot=180\", \"[N,O]\")",
            "Preserves structural style tokens (label=, rot=) and 3rd arg [highlight], replacing only theme/bg/ink: " + r3);

        Check(ExcelFormulaRewriter.TryRewriteImageStyle("=SMILES2IMG(A2, \"theme=bw\", $B$3)", "", out var r3DefaultHl) == FormulaRewriteStatus.Updated &&
              r3DefaultHl == "=SMILES2IMG(A2, , $B$3)",
            "Standard Color preserves 3rd arg [highlight] with omitted 2nd arg: " + r3DefaultHl);

        Check(ExcelFormulaRewriter.TryRewriteImageStyle("=SMILES2IMG(C5, D5, $B$3)", "theme=bw", out var r4) == FormulaRewriteStatus.Updated &&
              r4 == "=SMILES2IMG(C5, \"theme=bw \" & (D5), $B$3)",
            "Preserves dynamic style expression in arg 2 and highlight ref in arg 3: " + r4);

        Check(ExcelFormulaRewriter.TryRewriteImageStyle(r4, "theme=dark", out var r4Second) == FormulaRewriteStatus.Updated &&
              r4Second == "=SMILES2IMG(C5, \"theme=dark \" & (D5), $B$3)",
            "Repeated Batch Style unwraps previous batch prefix instead of nesting: " + r4Second);

        Check(ExcelFormulaRewriter.TryRewriteImageStyle(r4Second, "", out var r4Default) == FormulaRewriteStatus.Updated &&
              r4Default == "=SMILES2IMG(C5, D5, $B$3)",
            "Standard Color unwraps dynamic style batch prefix back to bare expression: " + r4Default);

        Check(ExcelFormulaRewriter.TryRewriteImageStyle("=SMILES2IMG(TRIM(A2), \"bg=white label=h\")", "", out var r5) == FormulaRewriteStatus.Updated &&
              r5 == "=SMILES2IMG(TRIM(A2), \"label=h\")",
            "Preserves nested call in arg 1 and label=h while stripping bg=white for Standard Color: " + r5);

        Check(ExcelFormulaRewriter.TryRewriteImageStyle("=SMILES2IMG(INCHI2SMILES(A2))", "bg=white", out var r6) == FormulaRewriteStatus.Updated &&
              r6 == "=SMILES2IMG(INCHI2SMILES(A2), \"bg=white\")",
            "Preserves nested INCHI2SMILES(A2) bridge in arg 1: " + r6);
        Check(ExcelFormulaRewriter.TryRewriteImageStyle("=INCHI2IMG(\"InChI=1S/C2H6O/c1-2-3/h3H,2H2,1H3\")", "bg=white", out _) == FormulaRewriteStatus.NotApplicable,
            "Removed INCHI2IMG is not rewritten by ExcelFormulaRewriter");
        Check(ExcelFormulaRewriter.TryRewriteImageStyle("=KET2IMG(A2)", "bg=white", out _) == FormulaRewriteStatus.NotApplicable,
            "Legacy removed KET2IMG is not rewritten by ExcelFormulaRewriter");

        Check(ExcelFormulaRewriter.TryRewriteImageStyle("=@_xll.SMILES2IMG.FLOAT('Sheet 1'!A2, \"label=num\")", "theme=bw", out var r7) == FormulaRewriteStatus.Updated &&
              r7 == "=@_xll.SMILES2IMG.FLOAT('Sheet 1'!A2, \"theme=bw label=num\")",
            "Preserves @ and _xll. prefixes, quoted sheet ref, and .FLOAT suffix: " + r7);

        Check(ExcelFormulaRewriter.TryRewriteImageStyle("=IF(A2=\"\", \"\", SMILES2IMG(A2))", "theme=bw", out _) == FormulaRewriteStatus.SkippedComposite,
            "Skips composite IF(..., SMILES2IMG(...)) formulas without corrupting them");
        Check(ExcelFormulaRewriter.TryRewriteImageStyle("=SMILES2IMG(A2) & \"\"", "theme=bw", out _) == FormulaRewriteStatus.SkippedComposite,
            "Skips image formula with trailing expression");
        Check(ExcelFormulaRewriter.TryRewriteImageStyle("=SUM(A1:A10)", "theme=bw", out _) == FormulaRewriteStatus.NotApplicable,
            "Ignores unrelated formulas");
        Check(ExcelFormulaRewriter.TryRewriteImageStyle("=IF(A1=\"SMILES2IMG(\", 1, 2)", "theme=bw", out _) == FormulaRewriteStatus.NotApplicable,
            "Does not confuse string literals mentioning SMILES2IMG( for composite formulas");

        // v2.1: StructureMetadata STYLE:/HL: round-trip & backward compatibility
        Check(StructureMetadata.FormatTitleWithStyle("CCO", null, null) == "SMILES:CCO", "FormatTitleWithStyle byte-identical when style & highlight empty");
        var styledTitle = StructureMetadata.FormatTitleWithStyle("CC(=O)Oc1ccccc1C(=O)O", "preset=acs label=stereo", "c1ccccc1");
        Check(StructureMetadata.ExtractSmiles(styledTitle) == "CC(=O)Oc1ccccc1C(=O)O", "ExtractSmiles stops at line 1 cleanly with STYLE:/HL: present");
        Check(StructureMetadata.ExtractStyle(styledTitle) == "preset=acs label=stereo", "ExtractStyle round-trips STYLE: line");
        Check(StructureMetadata.ExtractHighlight(styledTitle) == "c1ccccc1", "ExtractHighlight round-trips HL: line");

        // v2.1: TryRewriteImageStyleAndHighlight (single-cell full write vs multi-cell preservePerCell) & TryExtractTopLevelArgs
        Check(ExcelFormulaRewriter.TryExtractTopLevelArgs("=SMILES2IMG(A2, \"preset=acs\", \"c1ccccc1\")", out var fnEx, out var a1, out var a2, out var a3) &&
              fnEx == "SMILES2IMG" && a1 == "A2" && a2 == "\"preset=acs\"" && a3 == "\"c1ccccc1\"",
            "TryExtractTopLevelArgs extracts all 3 args cleanly");
        Check(ExcelFormulaRewriter.TryRewriteImageStyleAndHighlight("=SMILES2IMG(A2, \"preset=dark rot=90\", \"c1ccccc1\")", "preset=acs label=stereo", "[N,O]", preservePerCell: false, out var edSingle) == FormulaRewriteStatus.Updated &&
              edSingle == "=SMILES2IMG(A2, \"preset=acs label=stereo\", \"[N,O]\")",
            "Style Editor single-cell mode writes exact style & highlight: " + edSingle);
        Check(ExcelFormulaRewriter.TryRewriteImageStyleAndHighlight("=SMILES2IMG(A2, \"preset=dark rot=90 align=c1ccccc1\", $B$3)", "preset=acs label=stereo", "[N,O]", preservePerCell: true, out var edMulti) == FormulaRewriteStatus.Updated &&
              edMulti == "=SMILES2IMG(A2, \"preset=acs label=stereo rot=90 align=c1ccccc1\", $B$3)",
            "Style Editor multi-cell preservePerCell keeps rot=, align=, and 3rd arg highlight: " + edMulti);

        Check(ExcelFormulaRewriter.TryRewriteImageStyle("=SMILES2IMG(A2, \"preset=expanded label=stereo\")", "", out var rExpToStd) == FormulaRewriteStatus.Updated &&
              rExpToStd == "=SMILES2IMG(A2, \"label=stereo\")",
            "Switching from preset=expanded back to Standard Color drops expanded H while preserving label=stereo: " + rExpToStd);
        Check(ExcelFormulaRewriter.TryRewriteImageStyle("=SMILES2IMG(A2, \"preset=expanded label=none,stereo\")", "preset=acs-color", out var rExpNoneToAcsColor) == FormulaRewriteStatus.Updated &&
              rExpNoneToAcsColor == "=SMILES2IMG(A2, \"preset=acs-color label=stereo\")",
            "Switching from preset=expanded label=none,stereo to ACS Color strips stale none prefix cleanly: " + rExpNoneToAcsColor);
        Check(ExcelFormulaRewriter.TryRewriteImageStyle("=SMILES2IMG(A2, \"label=h,stereo\")", "preset=expanded", out var rHToExp) == FormulaRewriteStatus.Updated &&
              rHToExp == "=SMILES2IMG(A2, \"preset=expanded label=stereo\")",
            "Switching to preset=expanded deduplicates redundant h flag while preserving stereo: " + rHToExp);

        PassSuite("Unit: Lossless ExcelFormulaRewriter & STYLE:/HL: Metadata for Style Presets");
    }

    private static void RunMouseDoubleClickHookFilterTests()
    {
        var dblClick = (IntPtr)0x0203;
        Check(ThreadMouseDoubleClickHook.ShouldHandleDoubleClick(0, dblClick, 1, "EXCEL7", ["EXCEL7"]),
            "Accepts HC_ACTION double-click in EXCEL7 client area");
        Check(ThreadMouseDoubleClickHook.ShouldHandleDoubleClick(0, dblClick, 1, "_WwG", ["_WwG"]),
            "Accepts HC_ACTION double-click in Word _WwG client area");
        Check(ThreadMouseDoubleClickHook.ShouldHandleDoubleClick(0, dblClick, 1, "mdiClass", ["mdiClass", "paneClassDC"]),
            "Accepts HC_ACTION double-click in PowerPoint mdiClass client area");
        Check(!ThreadMouseDoubleClickHook.ShouldHandleDoubleClick(3, dblClick, 1, "EXCEL7", ["EXCEL7"]),
            "Rejects HC_NOREMOVE hook calls");
        Check(!ThreadMouseDoubleClickHook.ShouldHandleDoubleClick(-1, dblClick, 1, "EXCEL7", ["EXCEL7"]),
            "Rejects negative nCode hook calls");
        Check(!ThreadMouseDoubleClickHook.ShouldHandleDoubleClick(0, dblClick, 2, "EXCEL7", ["EXCEL7"]),
            "Rejects non-client hits (e.g. HTCAPTION / borders)");
        Check(!ThreadMouseDoubleClickHook.ShouldHandleDoubleClick(0, dblClick, 1, "NetUIHWND", ["EXCEL7"]),
            "Rejects ribbon / task pane NetUIHWND double-clicks");
        Check(!ThreadMouseDoubleClickHook.ShouldHandleDoubleClick(0, dblClick, 1, "PPTFrameClass", ["mdiClass", "paneClassDC"]),
            "Rejects frame/chrome window double-clicks in PowerPoint");

        PassSuite("Unit: ThreadMouseDoubleClickHook HC_ACTION, Hit-Test & Canvas Class Filtering");
    }

    private static void RunWinFormsDialogsIconsAndClipboardTests()
    {
        Check(UiIcons.MoleculeInfoIcon != null && UiIcons.MoleculeInfoIcon.Handle != IntPtr.Zero, "UiIcons.MoleculeInfoIcon has valid handle");
        Check(UiIcons.AboutIcon != null && UiIcons.AboutIcon.Handle != IntPtr.Zero, "UiIcons.AboutIcon has valid handle");
        Check(UiIcons.ChemicalIcon != null && UiIcons.ChemicalIcon.Handle != IntPtr.Zero, "UiIcons.ChemicalIcon has valid handle");
        Check(UiIcons.Molstar3DIcon != null && UiIcons.Molstar3DIcon.Handle != IntPtr.Zero, "UiIcons.Molstar3DIcon has valid handle");
        Check(UiIcons.GetPropertyIcon("Rings & Aromaticity") != null, "UiIcons.GetPropertyIcon('Rings & Aromaticity') valid");
        Check(UiIcons.GetPropertyIcon("3D Complexity (Fsp3)") != null, "UiIcons.GetPropertyIcon('3D Complexity (Fsp3)') valid");
        using (var appLogo = UiIcons.CreateAppLogoBitmap(64))
        {
            Check(appLogo.Width == 64 && appLogo.Height == 64, "UiIcons.CreateAppLogoBitmap(64) renders 64x64 brand mark");
        }

        Check(AboutDialog.GetDocsUrl("Excel") == "https://naramdash.github.io/func_SMILES2IMG/excel/", "GetDocsUrl routes Excel to /excel/");
        Check(AboutDialog.GetDocsUrl("Word") == "https://naramdash.github.io/func_SMILES2IMG/word/", "GetDocsUrl routes Word to /word/");
        Check(AboutDialog.GetDocsUrl("PowerPoint") == "https://naramdash.github.io/func_SMILES2IMG/powerpoint/", "GetDocsUrl routes PowerPoint to /powerpoint/");
        Check(AboutDialog.GetDocsUrl(null) == "https://naramdash.github.io/func_SMILES2IMG/", "GetDocsUrl defaults to root docs URL");

        using (var aboutDlg = new AboutDialog("Excel"))
        {
            Check(aboutDlg is not null && !string.IsNullOrWhiteSpace(aboutDlg.Text), "AboutDialog instantiated with window title");
            Check(aboutDlg!.TargetDocsUrl == "https://naramdash.github.io/func_SMILES2IMG/excel/", "AboutDialog stores host-specific TargetDocsUrl");
            Check(FindButton(aboutDlg, "Open Docs") != null, "AboutDialog contains 'Open Docs' action button");
        }

        static System.Windows.Forms.Button? FindButton(System.Windows.Forms.Control root, string text)
        {
            foreach (System.Windows.Forms.Control child in root.Controls)
            {
                if (child is System.Windows.Forms.Button btn && btn.Text == text) return btn;
                var nested = FindButton(child, text);
                if (nested != null) return nested;
            }
            return null;
        }

        var ccoInfo = MoleculeRenderer.TryGetMoleculeInfo("CCO")!;
        using (var ccoDlg = new MoleculeInfoDialog(ccoInfo))
        {
            Check(ccoDlg.Icon != null && ccoDlg.Icon.Handle != IntPtr.Zero, "MoleculeInfoDialog instantiated with valid Win32 icon handle");
            var previewPic = FindPictureBox(ccoDlg);
            Check(previewPic != null && previewPic!.ContextMenuStrip != null && previewPic.ContextMenuStrip!.Items.Count == 2,
                "MoleculeInfoDialog 2D preview exposes SVG/PNG copy context menu");
        }

        // Verify multi-component / salt notice appears in MoleculeInfoDialog header subtitle
        var saltInfo = MoleculeRenderer.TryGetMoleculeInfo("CC(=O)O.[Na+]")!;
        using (var saltDlg = new MoleculeInfoDialog(saltInfo))
        {
            static bool HasLabelContaining(System.Windows.Forms.Control root, string needle)
            {
                foreach (System.Windows.Forms.Control child in root.Controls)
                {
                    if (child is System.Windows.Forms.Label l && l.Text.Contains(needle)) return true;
                    if (HasLabelContaining(child, needle)) return true;
                }
                return false;
            }
            Check(HasLabelContaining(saltDlg, "Multi-component (2 fragments"),
                "MoleculeInfoDialog displays multi-component/salt notice for disconnected SMILES");
        }

        // Regression: MoleculeInfoDialog omits quantitative rows for R-group queries and shows "—" when LogP is unavailable
        static System.Windows.Forms.DataGridView? FindGrid(System.Windows.Forms.Control root)
        {
            foreach (System.Windows.Forms.Control child in root.Controls)
            {
                if (child is System.Windows.Forms.DataGridView g) return g;
                var nested = FindGrid(child);
                if (nested != null) return nested;
            }
            return null;
        }

        var rGroupInfo = MoleculeRenderer.TryGetMoleculeInfo("*c1ccccc1")!;
        using (var rGroupDlg = new MoleculeInfoDialog(rGroupInfo))
        {
            var grid = FindGrid(rGroupDlg)!;
            var props = Enumerable.Range(0, grid.Rows.Count).Select(i => Convert.ToString(grid.Rows[i].Cells[1].Value) ?? "").ToList();
            Check(!props.Contains("Molecular Weight") && !props.Contains("LogP / TPSA") && !props.Contains("3D Complexity (Fsp3)") && props.Contains("Canonical SMILES"),
                "R-group MoleculeInfoDialog omits fake MW/LogP/TPSA/Fsp3 rows while keeping Canonical SMILES");
        }

        var partialInfo = new MoleculeInfo
        {
            Formula = "C2H6O",
            MolecularWeight = 46.07,
            HasLogP = false,
            LogP = 0.0,
            HasTpsa = true,
            Tpsa = 20.2,
            Smiles = "CCO"
        };
        using (var partialDlg = new MoleculeInfoDialog(partialInfo))
        {
            var grid = FindGrid(partialDlg)!;
            string? logpRowVal = null;
            for (int i = 0; i < grid.Rows.Count; i++)
            {
                if (Convert.ToString(grid.Rows[i].Cells[1].Value) == "LogP / TPSA")
                    logpRowVal = Convert.ToString(grid.Rows[i].Cells[2].Value);
            }
            Check(logpRowVal != null && logpRowVal!.Contains("LogP: —") && logpRowVal.Contains("TPSA: 20.2") && !logpRowVal.Contains("0.00"),
                $"Unavailable LogP displays em-dash instead of 0.00, got: {logpRowVal}");
        }

        // Verify ultra-long compound names keep the 2D header preview inside client bounds
        var longInfo = MoleculeRenderer.TryGetMoleculeInfo("CC(=O)Oc1ccccc1C(=O)O")!;
        longInfo.CompoundName = "(2S)-2-{[(R)-{[(2R,3S,4R,5R)-5-(4-aminopyrrolo[2,1-f][1,2,4]triazin-7-yl)-5-cyano-3,4-dihydroxytetrahydrofuran-2-yl]methoxy}(phenoxy)phosphoryl]amino}propanoate";
        using (var longDlg = new MoleculeInfoDialog(longInfo))
        {
            longDlg.CreateControl();
            longDlg.PerformLayout();
            var pic = FindPictureBox(longDlg);
            Check(pic != null && pic!.Right <= longDlg.ClientSize.Width,
                $"Long compound name keeps header 2D preview within client bounds ({pic?.Right} <= {longDlg.ClientSize.Width})");
        }

        static System.Windows.Forms.PictureBox? FindPictureBox(System.Windows.Forms.Control root)
        {
            foreach (System.Windows.Forms.Control child in root.Controls)
            {
                if (child is System.Windows.Forms.PictureBox pb) return pb;
                var nested = FindPictureBox(child);
                if (nested != null) return nested;
            }
            return null;
        }

        var summary = ccoInfo.FormatClipboardSummary();
        Check(SafeClipboard.SetText(summary), "SafeClipboard.SetText succeeds");
        Check(SafeClipboard.ContainsText() && SafeClipboard.GetText() == summary, "SafeClipboard.GetText round-trip");
        Check(SafeClipboard.SetTextAndHtml(ccoInfo.FormatMultiLine(), ccoInfo.FormatHtmlTable()), "SafeClipboard.SetTextAndHtml succeeds");
        Check(SafeClipboard.ContainsHtml(), "Clipboard contains DataFormats.Html");

        // Win32 multi-format ChemDraw clipboard round-trip (CDX + CDXML + MDLCT + CF_UNICODETEXT)
        Check(StructureConverter.TryConvertToChemDrawPayloads("CC(=O)Oc1ccccc1C(=O)O", out var aspCdx, out var aspCdxml, out var aspMdlct) &&
              aspCdx != null && !string.IsNullOrWhiteSpace(aspCdxml) && aspMdlct != null,
            "TryConvertToChemDrawPayloads builds Aspirin CDX + CDXML + MDLCT for clipboard test");
        Check(SafeClipboard.SetChemDrawFormats(aspCdx, aspCdxml, aspMdlct),
            "SafeClipboard.SetChemDrawFormats writes multi-format ChemDraw clipboard transaction");
        Check(SafeClipboard.ContainsChemDrawFormat(),
            "SafeClipboard.ContainsChemDrawFormat detects registered ChemDraw clipboard formats");
        Check(SafeClipboard.TryGetChemDrawClipboardPayload(out var gotCdx, out var gotCdxml, out var gotMdlct) &&
              gotCdx != null && MoleculeRenderer.HasCdxMagicHeader(gotCdx) &&
              gotCdx.Length >= aspCdx!.Length && gotCdx.Take(aspCdx.Length).SequenceEqual(aspCdx) &&
              !string.IsNullOrWhiteSpace(gotCdxml) && gotCdxml!.Contains("<CDXML") &&
              !string.IsNullOrWhiteSpace(gotMdlct) && gotMdlct!.Contains("M  END"),
            "SafeClipboard.TryGetChemDrawClipboardPayload reads back binary CDX (VjCD0100), CDXML, and MDLCT");
        var plainCdxml = SafeClipboard.GetText();
        Check(!string.IsNullOrWhiteSpace(plainCdxml) && plainCdxml!.Contains("<CDXML") && plainCdxml.Contains("</CDXML>"),
            "SafeClipboard.GetText still returns clean CDXML text for Notepad/code editor compatibility");
        var pasteClipText = SafeClipboard.GetPasteStructureClipboardText();
        Check(MoleculeRenderer.IsCdxBase64(pasteClipText) &&
              PasteStructureWorkflow.TryResolveInput(pasteClipText, RenderOptions.Default, out var clipCdxRes, resolvePubChem: false) &&
              clipCdxRes != null && clipCdxRes.Smiles == "CC(=O)Oc1ccccc1C(=O)O" && !string.IsNullOrWhiteSpace(clipCdxRes.Ket),
            "SafeClipboard.GetPasteStructureClipboardText prioritizes binary CDX and resolves Aspirin cleanly");

        // Corrupt-body CDX header + valid companion CDXML -> AppendPasteStructureClipboardCandidates falls back cleanly to CDXML
        var corruptBodyCdx = new byte[24];
        Encoding.ASCII.GetBytes("VjCD0100").CopyTo(corruptBodyCdx, 0);
        Check(SafeClipboard.SetChemDrawFormats(corruptBodyCdx, aspCdxml, null),
            "SafeClipboard.SetChemDrawFormats writes corrupt-body CDX + valid CDXML for fallback test");
        var fallbackCandidates = new System.Collections.Generic.List<PasteStructureCandidate>(4);
        SafeClipboard.AppendPasteStructureClipboardCandidates(fallbackCandidates);
        Check(PasteStructureWorkflow.ResolveCandidates(fallbackCandidates, RenderOptions.Default, IntPtr.Zero, out var fbRes) == PasteStructureOutcome.Resolved &&
              fbRes != null && fbRes.Smiles == "CC(=O)Oc1ccccc1C(=O)O",
            "AppendPasteStructureClipboardCandidates transparently falls back from corrupt binary CDX to companion CDXML");

        // MoleculeActionHelper.CopyCdxml end-to-end populates native ChemDraw formats on Windows clipboard
        MoleculeActionHelper.CopyCdxml("Cn1cnc2c1c(=O)n(C)c(=O)n2C", "empty");
        Check(SafeClipboard.TryGetChemDrawClipboardPayload(out var cafCdx, out var cafCdxml, out _) &&
              MoleculeRenderer.HasCdxMagicHeader(cafCdx) &&
              MoleculeRenderer.IsCdxml(cafCdxml) &&
              MoleculeRenderer.TryConvertToInchiKey("CDX:" + Convert.ToBase64String(cafCdx!)) == MoleculeRenderer.TryConvertToInchiKey("Cn1cnc2c1c(=O)n(C)c(=O)n2C"),
            "MoleculeActionHelper.CopyCdxml populates native ChemDraw CDX + CDXML matching exact Caffeine InChIKey");

        // Switching clipboard back to plain text clears ChemDraw binary formats cleanly
        Check(SafeClipboard.SetText("CCO"), "SafeClipboard.SetText('CCO') clears previous ChemDraw formats");
        Check(!SafeClipboard.ContainsChemDrawFormat() && SafeClipboard.GetPasteStructureClipboardText() == "CCO",
            "GetPasteStructureClipboardText returns plain text 'CCO' without stale ChemDraw binary payloads");

        FloatingToast.Show("Test Molecule", "CCO", isWarning: false);
        FloatingToast.Show("Test Warning", "Notice", isWarning: true);
        FloatingToast.Shutdown();

        string? capturedTempPath = null;
        var tempResult = TempFileScope.WithTempFile(new byte[] { 1, 2, 3, 4 }, "unit_probe", "bin", path =>
        {
            capturedTempPath = path;
            Check(File.Exists(path) && File.ReadAllBytes(path).Length == 4, "WithTempFile writes payload to existing temp file");
            return 42;
        });
        Check(tempResult == 42 && capturedTempPath != null && !File.Exists(capturedTempPath), "WithTempFile cleans up temp file after completion");
        Check(MolstarSessionManager.FormatTitle("4HHB") == "Mol* 3D: 4HHB" &&
              MolstarSessionManager.FormatTitle("") == "Mol* 3D: Structure",
            "MolstarSessionManager.FormatTitle formats valid PDB and default title consistently");

        PassSuite("Unit: WinForms Dialogs (AboutDialog, MoleculeInfoDialog), GDI+ UiIcons & SafeClipboard");
    }

    private static void RunSemVerComparisonTests()
    {
        Check(!AboutDialog.IsNewerVersion("v1.6.0", "v1.7.0-preview.5"), "1.6.0 is not newer than 1.7.0-preview.5");
        Check(!AboutDialog.IsNewerVersion("1.6.0", "1.7.0-preview.5"), "1.6.0 is not newer than 1.7.0-preview.5 without 'v'");
        Check(!AboutDialog.IsNewerVersion("1.7.0-preview.6", "1.7.0-preview.5"), "preview updates are ignored");
        Check(!AboutDialog.IsNewerVersion("1.8.0-preview.1", "1.7.0-preview.5"), "higher preview updates are ignored");
        Check(AboutDialog.IsNewerVersion("v1.7.0", "1.7.0-preview.5"), "1.7.0 stable is newer than 1.7.0-preview.5");
        Check(AboutDialog.IsNewerVersion("2.0.0", "1.7.0-preview.5"), "2.0.0 stable is newer than 1.7.0-preview.5");
        Check(!AboutDialog.IsNewerVersion("1.6.9", "1.7.0"), "1.6.9 is not newer than 1.7.0");
        Check(!AboutDialog.IsNewerVersion(null, "1.7.0"), "null is not newer");
        Check(AboutDialog.IsNewerVersion("v1.8.0", "v1.8.0-preview.4"), "1.8.0 stable is newer than 1.8.0-preview.4");
        Check(!AboutDialog.IsNewerVersion("v1.8.0", "v1.8.0"), "1.8.0 is not newer than 1.8.0");

        PassSuite("Unit: AboutDialog.IsNewerVersion SemVer Comparison Logic");
    }

    private static void RunShutdownLifecycleAndNativeLoaderTests()
    {
        // 1. FloatingToast resident STA thread lifecycle: start -> shutdown -> idempotent shutdown -> restart -> shutdown
        FloatingToast.Shutdown();
        Check(!FloatingToast.IsResidentRunning, "FloatingToast starts cleanly stopped before Show");

        FloatingToast.Show("Lifecycle", "CCO", ToastKind.Copied, durationMs: 800);
        Check(FloatingToast.IsResidentRunning, "FloatingToast starts resident STA loop on Show");

        FloatingToast.Shutdown();
        Check(!FloatingToast.IsResidentRunning, "FloatingToast.Shutdown stops resident STA thread cleanly");

        FloatingToast.Shutdown();
        Check(!FloatingToast.IsResidentRunning, "FloatingToast.Shutdown is idempotent on repeat calls");

        FloatingToast.Show("Lifecycle Restart", "c1ccccc1", ToastKind.Info, durationMs: 800);
        Check(FloatingToast.IsResidentRunning, "FloatingToast cleanly restarts after Shutdown");

        FloatingToast.Shutdown();
        Check(!FloatingToast.IsResidentRunning, "FloatingToast cleanly stops after restart");

        // 2. NetworkPolicyManager watcher lifecycle: start -> stop -> idempotent stop -> restart -> live reload -> stop
        var watcherTempDir = Path.Combine(Path.GetTempPath(), $"smiles2img_watch_{Guid.NewGuid():N}");
        Directory.CreateDirectory(watcherTempDir);
        var watcherSettingsPath = Path.Combine(watcherTempDir, "settings.json");
        try
        {
            using (NetworkPolicyManager.UseIsolatedTestScope(watcherSettingsPath, envOfflineOverride: false, gpoOfflineOverride: false))
            {
                NetworkPolicyManager.StopWatcher();
                Check(!NetworkPolicyManager.IsWatcherRunning, "NetworkPolicyManager watcher stopped initially");

                NetworkPolicyManager.EnsureWatcherStarted();
                Check(NetworkPolicyManager.IsWatcherRunning, "NetworkPolicyManager.EnsureWatcherStarted starts watcher");

                NetworkPolicyManager.StopWatcher();
                Check(!NetworkPolicyManager.IsWatcherRunning, "NetworkPolicyManager.StopWatcher disposes watcher");

                NetworkPolicyManager.StopWatcher();
                Check(!NetworkPolicyManager.IsWatcherRunning, "NetworkPolicyManager.StopWatcher is idempotent");

                using var reloadedSignal = new ManualResetEventSlim(false);
                void OnPolicyReloaded(bool isOn, bool trans) => reloadedSignal.Set();
                NetworkPolicyManager.PolicyChanged += OnPolicyReloaded;
                try
                {
                    NetworkPolicyManager.EnsureWatcherStarted();
                    Check(NetworkPolicyManager.IsWatcherRunning, "NetworkPolicyManager watcher restarts cleanly after StopWatcher");

                    File.WriteAllText(
                        watcherSettingsPath,
                        "{\"allowPubChemLookup\":false,\"allowMolstarRemoteFetch\":true,\"allowUpdateCheck\":true}",
                        Encoding.UTF8);

                    Check(reloadedSignal.Wait(2500), "Restarted settings.json watcher detects external update and fires PolicyChanged");
                    Check(!NetworkPolicyManager.AllowPubChemLookup, "Restarted watcher synced updated allowPubChemLookup=false");
                }
                finally
                {
                    NetworkPolicyManager.PolicyChanged -= OnPolicyReloaded;
                    NetworkPolicyManager.StopWatcher();
                }

                Check(!NetworkPolicyManager.IsWatcherRunning, "NetworkPolicyManager watcher stopped at end of test");
            }
        }
        finally
        {
            try { if (Directory.Exists(watcherTempDir)) Directory.Delete(watcherTempDir, recursive: true); } catch { }
        }

        // 3. NativeIndigo CRT & WebView2Loader duplicate-load guards
        IntPtr FakeLoaded(string _) => new IntPtr(0x1234);
        IntPtr FakeNotLoaded(string _) => IntPtr.Zero;

        Check(NativeIndigo.ShouldSkipPreloadCrt("vcruntime140.dll", FakeLoaded), "Skips vcruntime140.dll when host already loaded it");
        Check(NativeIndigo.ShouldSkipPreloadCrt("VCRUNTIME140_1.DLL", FakeLoaded), "Skips vcruntime140_1.dll case-insensitively when loaded");
        Check(NativeIndigo.ShouldSkipPreloadCrt("msvcp140.dll", FakeLoaded), "Skips msvcp140.dll when host already loaded it");
        Check(!NativeIndigo.ShouldSkipPreloadCrt("vcruntime140.dll", FakeNotLoaded), "Loads bundled vcruntime140.dll when not yet in process");
        Check(!NativeIndigo.ShouldSkipPreloadCrt("indigo.dll", FakeLoaded), "Never skips indigo.dll");
        Check(!NativeIndigo.ShouldSkipPreloadCrt("smiles2img_rdkit.dll", FakeLoaded), "Never skips smiles2img_rdkit.dll");

        Check(!NativeIndigo.ShouldSetWebView2LoaderFolder(FakeLoaded), "Skips SetLoaderDllFolderPath when host already loaded WebView2Loader.dll");
        Check(NativeIndigo.ShouldSetWebView2LoaderFolder(FakeNotLoaded), "Configures loader folder when WebView2Loader.dll is not yet loaded");

        var fakeHostRoot = Path.Combine(Path.GetTempPath(), $"smiles2img_host_{Guid.NewGuid():N}");
        var fakeBundleRoot = Path.Combine(Path.GetTempPath(), $"smiles2img_bundle_{Guid.NewGuid():N}");
        Directory.CreateDirectory(fakeHostRoot);
        Directory.CreateDirectory(fakeBundleRoot);
        try
        {
            var fakeHostExe = Path.Combine(fakeHostRoot, "EXCEL.EXE");
            Check(NativeIndigo.ResolvePreferredWebView2LoaderDirectory(fakeBundleRoot, fakeHostExe) == fakeBundleRoot,
                "Falls back to bundled WebView2Loader folder when host directory has no WebView2Loader.dll");

            File.WriteAllText(Path.Combine(fakeHostRoot, "WebView2Loader.dll"), "");
            Check(NativeIndigo.ResolvePreferredWebView2LoaderDirectory(fakeBundleRoot, fakeHostExe) == fakeHostRoot,
                "Prefers host executable directory when host ships WebView2Loader.dll");
        }
        finally
        {
            try { if (Directory.Exists(fakeHostRoot)) Directory.Delete(fakeHostRoot, recursive: true); } catch { }
            try { if (Directory.Exists(fakeBundleRoot)) Directory.Delete(fakeBundleRoot, recursive: true); } catch { }
        }

        // 4. Excel SmilesRibbon IDTExtensibility2 shutdown overrides & idempotent AddIn.Shutdown()
        var beginShutdownMethod = typeof(SmilesRibbon).GetMethod(
            nameof(SmilesRibbon.OnBeginShutdown),
            BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly);
        var disconnectMethod = typeof(SmilesRibbon).GetMethod(
            nameof(SmilesRibbon.OnDisconnection),
            BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly);
        Check(beginShutdownMethod != null, "SmilesRibbon directly overrides ExcelComAddIn.OnBeginShutdown");
        Check(disconnectMethod != null, "SmilesRibbon directly overrides ExcelComAddIn.OnDisconnection");

        var ribbon = new SmilesRibbon();
        Array emptyCustom = Array.Empty<object>();
        AddIn.IsOpen = true;
        ribbon.OnBeginShutdown(ref emptyCustom);
        Check(!AddIn.IsOpen, "SmilesRibbon.OnBeginShutdown clears AddIn.IsOpen via AddIn.Shutdown()");
        ribbon.OnDisconnection(ext_DisconnectMode.ext_dm_HostShutdown, ref emptyCustom);
        new AddIn().AutoClose();
        Check(!AddIn.IsOpen, "Repeated shutdown callbacks (OnDisconnection / AutoClose) are idempotent");

        var wordAddIn = new WordAddIn();
        wordAddIn.OnBeginShutdown(ref emptyCustom);
        wordAddIn.OnDisconnection(Smiles2Img.Office.Com.ext_DisconnectMode.ext_dm_HostShutdown, ref emptyCustom);

        var pptAddIn = new PowerPointAddIn();
        pptAddIn.OnBeginShutdown(ref emptyCustom);
        pptAddIn.OnDisconnection(Smiles2Img.Office.Com.ext_DisconnectMode.ext_dm_HostShutdown, ref emptyCustom);

        MoleculeRenderer.IndigoSession renderingSession;
        using (var lease = MoleculeRenderer.BorrowSession())
        {
            renderingSession = lease.Session;
            var shutdown = new Thread(MoleculeRenderer.DisposeTrackedSessions);
            shutdown.Start();
            Check(shutdown.Join(5000), "Indigo shutdown can retire a session without waiting for the rendering thread");
            Check(!renderingSession.IsDisposed, "An in-flight Indigo session survives shutdown until its lease ends");
            using var molecule = renderingSession.Indigo.loadMolecule("CCO");
            Check(molecule.countAtoms() == 3, "The retired Indigo session can finish in-flight rendering");
        }
        Check(renderingSession.IsDisposed, "Releasing the final Indigo lease disposes the retired session");
        using (var nextSession = MoleculeRenderer.BorrowSession())
            Check(!ReferenceEquals(renderingSession, nextSession.Session), "Rendering after shutdown creates a fresh Indigo session");

        PassSuite("Unit: Shutdown Lifecycle (Excel/Word/PPT, FloatingToast, Watcher) & Native Loader Deduplication");
    }
}
