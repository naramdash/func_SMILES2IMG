using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;
using Smiles2Img.Rendering;

namespace Smiles2Img.UI;

public sealed class BatchStyleMenuSpec
{
    public string MenuId { get; set; } = "";
    public string Screentip { get; set; } = "";
    public string Supertip { get; set; } = "";
    public string ColorBtnId { get; set; } = "";
    public string BwBtnId { get; set; } = "";
    public string WhiteBgBtnId { get; set; } = "";
    public string DarkBtnId { get; set; } = "";
}

public sealed class StructureToolsGroupSpec
{
    public string AppTag { get; set; } = "";
    public string CopySmilesScreentip { get; set; } = "";
    public string CopySmilesSupertip { get; set; } = "";
    public string CopyInchiSupertip { get; set; } = "";
    public string CopyCdxmlSupertip { get; set; } = "";
    public string CopyKetSupertip { get; set; } = "";
    public string CopySvgBtnId { get; set; } = "btnCopySvg";
    public string CopySvgScreentip { get; set; } = "Copy Scalable Vector Graphics (SVG)";
    public string CopySvgSupertip { get; set; } = "";
    public BatchStyleMenuSpec BatchStyle { get; set; } = new();
}

public sealed class ContextMenuSpec
{
    public string ContextMenuIdMso { get; set; } = "";
    public string MenuId { get; set; } = "";
    public string BtnPrefix { get; set; } = "";
    public string SepPrefix { get; set; } = "";
    public string InfoMenuId { get; set; } = "";
    public string InfoPrefix { get; set; } = "";
    public string OuterSeparatorId { get; set; } = "";
}

public sealed class ExcelRangeContextMenuSpec
{
    public string ContextMenuIdMso { get; set; } = "";
    public string PreSeparatorId { get; set; } = "";
    public string MenuId { get; set; } = "";
    public string InsertBtnPrefix { get; set; } = "";
    public string InsertMolstarBtnId { get; set; } = "";
    public string QuickInsertBtnId { get; set; } = "";
    public string SepPrefix { get; set; } = "";
    public string CopyBtnPrefix { get; set; } = "";
    public string InfoMenuId { get; set; } = "";
    public string InfoPrefix { get; set; } = "";
    public string TrailingSeparatorId { get; set; } = "";
}

/// <summary>
/// Builds shared Fluent Ribbon XML and context-menu fragments across Excel, Word, and PowerPoint add-ins
/// using System.Xml.Linq.XElement for guaranteed XML attribute escaping and structural validity.
/// All imageMso attributes reference verified icons listed in AGENTS.md and tests/Program.cs.
/// </summary>
public static class RibbonXmlBuilder
{
    public const string OnlineLookupToggleId = "tglOnlineLookup";
    private static readonly XNamespace Ns = "http://schemas.microsoft.com/office/2009/07/customui";

    private static XElement Elem(string localName, params object?[] content)
        => new(Ns + localName, content.Where(c => c != null));

    private static XAttribute? OptAttr(string name, string? value)
        => string.IsNullOrEmpty(value) ? null : new XAttribute(name, value!);

    private static XElement Button(
        string id,
        string label,
        string imageMso,
        string onAction,
        string? size = null,
        string? screentip = null,
        string? supertip = null) =>
        Elem("button",
            new XAttribute("id", id),
            new XAttribute("label", label),
            OptAttr("screentip", screentip),
            OptAttr("supertip", supertip),
            new XAttribute("imageMso", imageMso),
            OptAttr("size", size),
            new XAttribute("onAction", onAction));

    private static XElement Separator(string id, XAttribute? anchor = null)
        => Elem("menuSeparator", new XAttribute("id", id), anchor);

    public static string BuildCustomUiDocument(
        IEnumerable<XElement> tabGroups,
        IEnumerable<XElement> contextMenus,
        string? onLoad = null)
    {
        var root = Elem("customUI",
            OptAttr("onLoad", onLoad),
            Elem("ribbon",
                Elem("tabs",
                    Elem("tab",
                        new XAttribute("id", "tabSmiles"),
                        new XAttribute("label", "SMILES"),
                        tabGroups.Cast<object>().ToArray()))),
            Elem("contextMenus",
                contextMenus.Cast<object>().ToArray()));

        return root.ToString();
    }

    public static XElement BuildExcelInsertGroup() =>
        Elem("group",
            new XAttribute("id", "grpInsertMolecules"),
            new XAttribute("label", "Insert Structure"),
            Button("btnInsertMolecule", "Insert / Edit (SMILES)", "PensGallery", "OnInsertMolecule", "large",
                "Insert / Edit Structure (SMILES2IMG)",
                "Opens Ketcher editor to sketch chemical structures or simple reactions and insert them into the active cell as formulas (=SMILES2IMG)."),
            Button("btnInsertInchiMolecule", "Insert / Edit (InChI)", "TextBoxInsert", "OnInsertInchiMolecule", "large",
                "Insert / Edit Structure (INCHI2IMG)",
                "Opens Ketcher editor to sketch single-molecule chemical structures and insert them into the active cell as formulas (=INCHI2IMG)."),
            Button("btnInsertMolstar", "3D Structure (Mol*)", "Insert3DModelFromFile", "OnInsertMolstar", "large",
                "Mol* 3D Macromolecular Viewer",
                "Opens Mol* 3D viewer to download PDB structures, visualize macromolecules, and insert interactive 3D models (.glb) or 2D images onto the worksheet."),
            Button("btnQuickInsert", "Paste Structure", "Paste", "OnQuickInsert", "large",
                "Paste Structure from Clipboard or Cell",
                "Converts active-cell, multi-cell column, or clipboard SMILES, InChI, CDXML, or chemical names/CAS (e.g. Aspirin) into structure formulas without opening the editor."));

    public static XElement BuildOfficeInsertGroup(
        string insertSupertip,
        string molstarScreentip,
        string molstarSupertip,
        string quickInsertScreentip,
        string quickInsertSupertip) =>
        Elem("group",
            new XAttribute("id", "grpInsertMolecules"),
            new XAttribute("label", "Insert Structure"),
            Button("btnInsertMolecule", "Insert / Edit Structure", "PensGallery", "OnInsertMolecule", "large",
                "EPAM Ketcher Molecule Editor", insertSupertip),
            Button("btnInsertMolstar", "3D Structure (Mol*)", "Insert3DModelFromFile", "OnInsertMolstar", "large",
                molstarScreentip, molstarSupertip),
            Button("btnQuickInsert", "Paste Structure", "Paste", "OnQuickInsert", "large",
                quickInsertScreentip, quickInsertSupertip));

    public static XElement BuildRibbonStructureToolsGroup(StructureToolsGroupSpec spec) =>
        Elem("group",
            new XAttribute("id", "grpStructureTools"),
            new XAttribute("label", "Structure Tools"),
            Button("btnCopySmiles", "Copy SMILES", "Copy", "OnCopySmiles", "large",
                spec.CopySmilesScreentip, spec.CopySmilesSupertip),
            Button("btnCopyInchi", "Copy InChI", "SignatureLineInsert", "OnCopyInchi", "large",
                "Copy IUPAC InChI", spec.CopyInchiSupertip),
            Elem("splitButton",
                new XAttribute("id", $"split{spec.AppTag}CopySvg"),
                new XAttribute("size", "large"),
                Button(spec.CopySvgBtnId, "Copy SVG", "CopyPicture", "OnCopySvg",
                    screentip: spec.CopySvgScreentip, supertip: spec.CopySvgSupertip),
                Elem("menu",
                    new XAttribute("id", $"menu{spec.AppTag}CopySvgMore"),
                    Button($"btn{spec.AppTag}CopyCdxml", "Copy CDXML (ChemDraw)", "Copy", "OnCopyCdxml",
                        screentip: "Copy ChemDraw XML (CDXML)",
                        supertip: spec.CopyCdxmlSupertip),
                    Button($"btn{spec.AppTag}CopyKet", "Copy KET (Ketcher)", "SmartArtInsert", "OnCopyKet",
                        screentip: "Copy Canvas Data (KET)",
                        supertip: spec.CopyKetSupertip))),
            BuildRibbonMoleculeInfoMenu(spec.AppTag),
            BuildRibbonBatchStyleMenu(spec.BatchStyle));

    public static XElement BuildExcelDiagnosticsGroup() =>
        Elem("group",
            new XAttribute("id", "grpDiagnostics"),
            new XAttribute("label", "Diagnostics"),
            Elem("menu",
                new XAttribute("id", "menuDiagnostics"),
                new XAttribute("label", "Diagnostics"),
                new XAttribute("screentip", "func_SMILES2IMG Diagnostics & Cache Tools"),
                new XAttribute("supertip", "Open the parser diagnostics log or reset and rebuild the workbook's in-cell image cache."),
                new XAttribute("imageMso", "WatchWindow"),
                new XAttribute("size", "large"),
                Button("btnOpenDiagnostics", "Show Diagnostics Log", "WatchWindow", "OnShowDiagnostics"),
                Button("btnResetImageCache", "Reset & Rebuild Image Cache", "FileDocumentInspect", "OnResetImageCache")));

    public static XElement BuildRibbonNetworkGroup(string groupId = "grpNetwork") =>
        Elem("group",
            new XAttribute("id", groupId),
            new XAttribute("label", "Network"),
            Elem("toggleButton",
                new XAttribute("id", OnlineLookupToggleId),
                new XAttribute("size", "large"),
                new XAttribute("imageMso", "GetExternalDataFromWeb"),
                new XAttribute("getLabel", "GetOnlineLookupLabel"),
                new XAttribute("getScreentip", "GetOnlineLookupScreentip"),
                new XAttribute("getSupertip", "GetOnlineLookupSupertip"),
                new XAttribute("getPressed", "GetOnlineLookupPressed"),
                new XAttribute("getEnabled", "GetOnlineLookupEnabled"),
                new XAttribute("onAction", "OnToggleOnlineLookup")));

    public static XElement BuildRibbonAboutGroup(
        string groupId,
        string docsBtnId,
        string aboutBtnId,
        string appDisplayName) =>
        Elem("group",
            new XAttribute("id", groupId),
            new XAttribute("label", "About"),
            Button(docsBtnId, "Online Docs", "TableOfContentsGallery", "OnOpenDocs", "large",
                $"Open {appDisplayName} Online Documentation",
                $"Opens the official func_SMILES2IMG {appDisplayName} guide, interactive playbooks, and troubleshooting reference in your web browser."),
            Button(aboutBtnId, "About func_SMILES2IMG", "Info", "OnAbout", "large",
                "About func_SMILES2IMG",
                "Displays creator info, online documentation, GitHub repository link, and open-source third-party licenses."));

    public static XElement BuildRibbonMoleculeInfoMenu(string appTag) =>
        Elem("menu",
            new XAttribute("id", $"menuRibbon{appTag}MoleculeInfo"),
            new XAttribute("label", "Molecule Info"),
            new XAttribute("screentip", "Copy Molecule Info & Substance Properties"),
            new XAttribute("supertip", "Directly copy substance name, formula, MW, InChI, or open the detailed molecule properties window."),
            new XAttribute("imageMso", "FileProperties"),
            new XAttribute("size", "large"),
            Button($"btnRibbon{appTag}CopyName", "Copy Substance Name", "FontSize", "OnCopySubstanceName"),
            Button($"btnRibbon{appTag}CopyFormula", "Copy Chemical Formula", "Subscript", "OnCopyFormula"),
            Button($"btnRibbon{appTag}CopyMW", "Copy Molecular Weight (MW)", "Calculator", "OnCopyMolecularWeight"),
            Button($"btnRibbon{appTag}SubCopySmiles", "Copy SMILES", "Copy", "OnCopySmiles"),
            Button($"btnRibbon{appTag}SubCopyInchi", "Copy InChI", "SignatureLineInsert", "OnCopyInchi"),
            Button($"btnRibbon{appTag}SubCopyInchiKey", "Copy InChIKey", "FilePermission", "OnCopyInchiKey"),
            Button($"btnRibbon{appTag}SubCopySvg", "Copy Vector SVG", "CopyPicture", "OnCopySvg"),
            Button($"btnRibbon{appTag}CopyAllSummary", "Copy All Summary (Text)", "FileDocumentInspect", "OnCopyAllSummary"),
            Button($"btnRibbon{appTag}CopyTsvRow", "Copy as Excel Row (TSV Columns)", "TableInsert", "OnCopyTsvRow"),
            Button($"btnRibbon{appTag}CopyMultiLine", "Copy as Multi-Line List", "Bullets", "OnCopyMultiLine"),
            Button($"btnRibbon{appTag}CopyMarkdown", "Copy as Markdown Table", "TableOfContentsGallery", "OnCopyMarkdown"),
            Separator($"sepRibbon{appTag}SubDialog"),
            Button($"btnRibbon{appTag}ShowDialog", "Detailed Molecule Info Window...", "FileProperties", "OnCopyMoleculeInfo"));

    public static XElement BuildRibbonBatchStyleMenu(BatchStyleMenuSpec spec) =>
        Elem("menu",
            new XAttribute("id", spec.MenuId),
            new XAttribute("label", "Batch Style"),
            new XAttribute("screentip", spec.Screentip),
            new XAttribute("supertip", spec.Supertip),
            new XAttribute("imageMso", "PictureRecolorGallery"),
            new XAttribute("size", "large"),
            Button(spec.ColorBtnId, "Standard Color (Transparent)", "ColorMenu", "OnBatchStyleColorTrans"),
            Button(spec.BwBtnId, "Publication B&W (ACS Monochrome)", "BlackAndWhiteGrayscale", "OnBatchStyleBw"),
            Button(spec.WhiteBgBtnId, "White Background (Color)", "BlackAndWhiteLightGrayscale", "OnBatchStyleWhiteBg"),
            Button(spec.DarkBtnId, "Dark Mode (White Ink)", "BlackAndWhiteBlack", "OnBatchStyleDark"));

    private static XElement BuildContextMoleculeInfoMenu(string menuId, string prefix) =>
        Elem("menu",
            new XAttribute("id", menuId),
            new XAttribute("label", "Copy Molecule Info"),
            new XAttribute("imageMso", "GroupTaskProperties"),
            Button($"btnContext{prefix}CopyName", "Copy Substance Name", "PropertySheet", "OnCopySubstanceName"),
            Button($"btnContext{prefix}CopyFormula", "Copy Chemical Formula", "EquationInsertNew", "OnCopyFormula"),
            Button($"btnContext{prefix}CopyMW", "Copy Molecular Weight (MW)", "Calculator", "OnCopyMolecularWeight"),
            Button($"btnContext{prefix}SubCopySmiles", "Copy SMILES", "Copy", "OnCopySmiles"),
            Button($"btnContext{prefix}SubCopyInchi", "Copy InChI", "SignatureLineInsert", "OnCopyInchi"),
            Button($"btnContext{prefix}SubCopyInchiKey", "Copy InChIKey", "FilePermission", "OnCopyInchiKey"),
            Button($"btnContext{prefix}CopyAllSummary", "Copy All Summary (Text)", "FileDocumentInspect", "OnCopyAllSummary"),
            Button($"btnContext{prefix}CopyTsvRow", "Copy as Excel Row (TSV Columns)", "TableInsert", "OnCopyTsvRow"),
            Button($"btnContext{prefix}CopyMultiLine", "Copy as Multi-Line List", "Bullets", "OnCopyMultiLine"),
            Button($"btnContext{prefix}CopyMarkdown", "Copy as Markdown Table", "TableOfContentsGallery", "OnCopyMarkdown"),
            Separator($"sepContext{prefix}SubDialog"),
            Button($"btnContext{prefix}ShowDialog", "Detailed Molecule Info Window...", "GroupTaskProperties", "OnCopyMoleculeInfo"));

    private static XElement[] BuildContextStructureCopyButtons(
        string smilesBtnId,
        string inchiBtnId,
        string svgBtnId,
        string cdxmlBtnId,
        string ketBtnId) =>
    [
        Button(smilesBtnId, "Copy SMILES", "Copy", "OnCopySmiles"),
        Button(inchiBtnId, "Copy InChI", "SignatureLineInsert", "OnCopyInchi"),
        Button(svgBtnId, "Copy Vector SVG", "CopyPicture", "OnCopySvg"),
        Button(cdxmlBtnId, "Copy CDXML (ChemDraw)", "Copy", "OnCopyCdxml"),
        Button(ketBtnId, "Copy Canvas Data (KET)", "SmartArtInsert", "OnCopyKet")
    ];

    public static XElement BuildObjectContextMenu(ContextMenuSpec spec) =>
        BuildStandardContextMenu(spec, new XAttribute("insertBeforeMso", "Cut"), "PensGallery");

    public static XElement BuildTextOrTableContextMenu(ContextMenuSpec spec) =>
        BuildStandardContextMenu(spec, new XAttribute("insertAfterMso", "PasteGalleryMini"), "EquationInsertNew");

    private static XElement BuildStandardContextMenu(ContextMenuSpec spec, XAttribute anchor, string insertImageMso)
    {
        var copyButtons = BuildContextStructureCopyButtons(
            $"{spec.BtnPrefix}CopySmiles",
            $"{spec.BtnPrefix}CopyInchi",
            $"{spec.BtnPrefix}CopySvg",
            $"{spec.BtnPrefix}CopyCdxml",
            $"{spec.BtnPrefix}CopyKet");

        var menuChildren = new List<object>
        {
            new XAttribute("id", spec.MenuId),
            new XAttribute("label", "Chemical Structure"),
            new XAttribute("imageMso", "EquationInsertNew"),
            new XAttribute(anchor),
            Button($"{spec.BtnPrefix}Insert", "Insert / Edit Structure...", insertImageMso, "OnInsertMolecule"),
            Button($"{spec.BtnPrefix}InsertMolstar", "3D Structure (Mol*)...", "Insert3DModelFromFile", "OnInsertMolstar"),
            Button($"{spec.BtnPrefix}QuickInsert", "Paste Structure", "Paste", "OnQuickInsert"),
            Separator($"{spec.SepPrefix}SubCopy")
        };
        menuChildren.AddRange(copyButtons);
        menuChildren.Add(Separator($"{spec.SepPrefix}SubInfo"));
        menuChildren.Add(BuildContextMoleculeInfoMenu(spec.InfoMenuId, spec.InfoPrefix));

        return Elem("contextMenu",
            new XAttribute("idMso", spec.ContextMenuIdMso),
            Elem("menu", menuChildren.ToArray()),
            Separator(spec.OuterSeparatorId, new XAttribute(anchor)));
    }

    public static XElement BuildPptFrameContextMenu()
    {
        var anchor = new XAttribute("insertAfterMso", "PasteGalleryMini");
        return Elem("contextMenu",
            new XAttribute("idMso", "ContextMenuFrame"),
            Elem("menu",
                new XAttribute("id", "menuContextPptFrame"),
                new XAttribute("label", "Chemical Structure"),
                new XAttribute("imageMso", "EquationInsertNew"),
                new XAttribute(anchor),
                Button("btnContextPptFrameInsert", "Insert / Edit Structure...", "EquationInsertNew", "OnInsertMolecule"),
                Button("btnContextPptFrameInsertMolstar", "3D Structure (Mol*)...", "Insert3DModelFromFile", "OnInsertMolstar"),
                Button("btnContextPptFrameQuickInsert", "Paste Structure", "Paste", "OnQuickInsert")),
            Separator("sepContextPptFrame", new XAttribute(anchor)));
    }

    public static XElement BuildExcelRangeContextMenu(ExcelRangeContextMenuSpec spec)
    {
        var anchor = new XAttribute("insertAfterMso", "PasteGalleryMini");
        var copyButtons = BuildContextStructureCopyButtons(
            $"{spec.CopyBtnPrefix}CopySmilesCell",
            $"{spec.CopyBtnPrefix}CopyInchiCell",
            $"{spec.CopyBtnPrefix}CopySvgCell",
            $"{spec.CopyBtnPrefix}CopyCdxmlCell",
            $"{spec.CopyBtnPrefix}CopyKetCell");

        var menuChildren = new List<object>
        {
            new XAttribute("id", spec.MenuId),
            new XAttribute("label", "Chemical Structure"),
            new XAttribute("imageMso", "EquationInsertNew"),
            new XAttribute(anchor),
            Button($"{spec.InsertBtnPrefix}InsertMolecule", "Insert / Edit Structure (SMILES2IMG)...", "EquationInsertNew", "OnInsertMolecule"),
            Button($"{spec.InsertBtnPrefix}InsertInchiMolecule", "Insert / Edit Structure (INCHI2IMG)...", "FunctionWizard", "OnInsertInchiMolecule"),
            Button(spec.InsertMolstarBtnId, "3D Structure (Mol*)...", "Insert3DModelFromFile", "OnInsertMolstar"),
            Button(spec.QuickInsertBtnId, "Paste Structure", "Paste", "OnQuickInsert"),
            Separator($"{spec.SepPrefix}SubCopy")
        };
        menuChildren.AddRange(copyButtons);
        menuChildren.Add(Separator($"{spec.SepPrefix}SubInfo"));
        menuChildren.Add(BuildContextMoleculeInfoMenu(spec.InfoMenuId, spec.InfoPrefix));

        return Elem("contextMenu",
            new XAttribute("idMso", spec.ContextMenuIdMso),
            Separator(spec.PreSeparatorId, new XAttribute(anchor)),
            Elem("menu", menuChildren.ToArray()),
            Separator(spec.TrailingSeparatorId, new XAttribute(anchor)));
    }
}
