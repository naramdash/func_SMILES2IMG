using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;
using Smiles2Img.Rendering;

namespace Smiles2Img.UI;

public sealed class StylePresetsMenuSpec
{
    public string AppTag { get; set; } = "";
    public string GroupId { get; set; } = "grpStyles";
    public string Screentip { get; set; } = "";
    public string Supertip { get; set; } = "";
    public string StandardBtnId { get; set; } = "";
    public string AcsBtnId { get; set; } = "";
    public string AcsColorBtnId { get; set; } = "";
    public string PatentBtnId { get; set; } = "";
    public string TextbookBtnId { get; set; } = "";
    public string ExpandedBtnId { get; set; } = "";
    public string SlideBtnId { get; set; } = "";
    public string DarkMonoBtnId { get; set; } = "";
    public string DarkBtnId { get; set; } = "";

    public static StylePresetsMenuSpec CreateStandard(string appTag) => new()
    {
        AppTag = appTag,
        GroupId = "grpStyles",
        Screentip = "Customize Style (Live Preview)",
        Supertip = "Opens the live-preview Style Editor to customize presets, bond thickness, theme, carbon labels, background, rotation, and substructure highlighting.",
        StandardBtnId = $"btn{appTag}StylePresetStandard",
        AcsBtnId = $"btn{appTag}StylePresetAcs",
        AcsColorBtnId = $"btn{appTag}StylePresetAcsColor",
        PatentBtnId = $"btn{appTag}StylePresetPatent",
        TextbookBtnId = $"btn{appTag}StylePresetTextbook",
        ExpandedBtnId = $"btn{appTag}StylePresetExpanded",
        SlideBtnId = $"btn{appTag}StylePresetSlide",
        DarkMonoBtnId = $"btn{appTag}StylePresetDarkMono",
        DarkBtnId = $"btn{appTag}StylePresetDark"
    };
}

public sealed class StructureToolsGroupSpec
{
    public string AppTag { get; set; } = "";
    public string CopySmilesScreentip { get; set; } = "";
    public string CopySmilesSupertip { get; set; } = "";
    public string CopyInchiSupertip { get; set; } = "";
    public string CopyInchiKeySupertip { get; set; } = "Extracts or converts the selected structure into a 27-character Standard InChIKey hash and copies it to the clipboard.";
    public string CopyCdxmlSupertip { get; set; } = "";
    public string CopyKetSupertip { get; set; } = "";
    public string CopySvgBtnId { get; set; } = "btnCopySvg";
    public string CopySvgScreentip { get; set; } = "Copy Scalable Vector Graphics (SVG)";
    public string CopySvgSupertip { get; set; } = "";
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

    public static ContextMenuSpec CreateStandard(string contextMenuIdMso, string appTag, string targetTag) => new()
    {
        ContextMenuIdMso = contextMenuIdMso,
        MenuId = $"menuContext{appTag}{targetTag}",
        BtnPrefix = $"btnContext{appTag}{targetTag}",
        SepPrefix = $"sepContext{appTag}{targetTag}",
        InfoMenuId = $"menuContext{appTag}{targetTag}MoleculeInfo",
        InfoPrefix = $"{appTag}{targetTag}",
        OuterSeparatorId = $"sepContext{appTag}{targetTag}Outer"
    };
}

public sealed class ExcelRangeContextMenuSpec
{
    public string ContextMenuIdMso { get; set; } = "";
    public string PreSeparatorId { get; set; } = "";
    public string MenuId { get; set; } = "";
    public string InsertBtnPrefix { get; set; } = "";
    public string InsertMolstarBtnId { get; set; } = "";
    public string PasteStructureBtnId { get; set; } = "";
    public string SepPrefix { get; set; } = "";
    public string CopyBtnPrefix { get; set; } = "";
    public string InfoMenuId { get; set; } = "";
    public string InfoPrefix { get; set; } = "";
    public string TrailingSeparatorId { get; set; } = "";
}

/// <summary>
/// Builds shared Fluent Ribbon XML and context-menu fragments across Excel, Word, and PowerPoint add-ins
/// using System.Xml.Linq.XElement for guaranteed XML attribute escaping and structural validity.
/// All imageMso attributes reference verified icons listed in .agents/ribbon-and-icons.md and UiAndRibbonUnitTests.cs.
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

    private static XElement CustomStructureButton(
        string id,
        string label,
        string iconTag,
        string onAction,
        string? size = null,
        string? screentip = null,
        string? supertip = null) =>
        Elem("button",
            new XAttribute("id", id),
            new XAttribute("label", label),
            OptAttr("screentip", screentip),
            OptAttr("supertip", supertip),
            new XAttribute("tag", iconTag),
            new XAttribute("getImage", "GetStructureRibbonImage"),
            OptAttr("size", size),
            new XAttribute("onAction", onAction));

    private static XElement CompactIconButton(
        string id,
        string label,
        string tag,
        string onAction,
        string screentip,
        string supertip) =>
        Elem("button",
            new XAttribute("id", id),
            new XAttribute("label", label),
            new XAttribute("showLabel", "false"),
            new XAttribute("tag", tag),
            new XAttribute("getImage", "GetStylePresetImage"),
            new XAttribute("screentip", screentip),
            new XAttribute("supertip", supertip),
            new XAttribute("onAction", onAction));

    private static XElement Separator(string id, XAttribute? anchor = null, string? title = null)
        => Elem("menuSeparator", new XAttribute("id", id), anchor, OptAttr("title", title));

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

    public static XElement BuildOfficeInsertGroup(
        string insertSupertip,
        string molstarScreentip,
        string molstarSupertip,
        string pasteStructureScreentip,
        string pasteStructureSupertip,
        string insertScreentip = "EPAM Ketcher Molecule Editor",
        bool splitExcelInCellAndFloat = false)
    {
        var items = new List<object>
        {
            new XAttribute("id", "grpInsertMolecules"),
            new XAttribute("label", "Insert Structure")
        };

        if (splitExcelInCellAndFloat)
        {
            items.Add(CustomStructureButton("btnInsertCellFormula", "Insert / Edit In-cell", "struct-incell-32", "OnInsertCellFormula", "large",
                insertScreentip, insertSupertip));
            items.Add(CustomStructureButton("btnInsertFloating2D", "Insert / Edit Float", "struct-float-32", "OnInsertFloating2D", "large",
                "Insert / Edit Floating 2D Picture (KET)",
                "Opens Ketcher 2D to insert a standalone floating 2D picture (KET) over the worksheet — or edits the selected floating 2D picture in place. Preserves full layout, multi-step reaction arrows, text annotations, and R-groups."));
        }
        else
        {
            items.Add(CustomStructureButton("btnInsertMolecule", "Insert / Edit Structure", "struct-float-32", "OnInsertMolecule", "large",
                insertScreentip, insertSupertip));
        }

        items.Add(Button("btnInsertMolstar", "3D Structure (Mol*)", "Insert3DModelFromFile", "OnInsertMolstar", "large",
            molstarScreentip, molstarSupertip));
        items.Add(Button("btnPasteStructure", "Paste Structure", "Paste", "OnPasteStructure", "large",
            pasteStructureScreentip, pasteStructureSupertip));

        return Elem("group", items.ToArray());
    }

    public static XElement BuildStandardStructureToolsGroup(
        string appTag,
        string? copySvgBtnId = null,
        string copySmilesScreentip = "Copy SMILES of Selected Molecule",
        string copySmilesSupertip = "Extract SMILES string from the selected molecule and copy it to the clipboard. Click the arrow for InChI and InChIKey.",
        string copyInchiSupertip = "Extract or convert the selected molecular structure into an IUPAC InChI string and copy to clipboard.",
        string copyInchiKeySupertip = "Extract or convert the selected molecular structure into a 27-character Standard InChIKey hash and copy to clipboard.",
        string copyCdxmlSupertip = "Converts the selected molecular structure or reaction into native binary ChemDraw CDX + CDXML so you can press Ctrl+V directly in ChemDraw (and still paste CDXML text in editors).",
        string copyKetSupertip = "Extracts or converts the selected molecule image into native Ketcher JSON (KET) and copies it to the clipboard.",
        string copySvgScreentip = "Copy Scalable Vector Graphics (SVG)",
        string copySvgSupertip = "Renders the selected molecule or reaction into crisp vector SVG and copies it to the clipboard for Office 365, Illustrator, Inkscape, or HTML.") =>
        BuildRibbonStructureToolsGroup(new StructureToolsGroupSpec
        {
            AppTag = appTag,
            CopySmilesScreentip = copySmilesScreentip,
            CopySmilesSupertip = copySmilesSupertip,
            CopyInchiSupertip = copyInchiSupertip,
            CopyInchiKeySupertip = copyInchiKeySupertip,
            CopyCdxmlSupertip = copyCdxmlSupertip,
            CopyKetSupertip = copyKetSupertip,
            CopySvgBtnId = copySvgBtnId ?? $"btn{appTag}CopySvg",
            CopySvgScreentip = copySvgScreentip,
            CopySvgSupertip = copySvgSupertip
        });

    public static XElement BuildRibbonStructureToolsGroup(StructureToolsGroupSpec spec) =>
        Elem("group",
            new XAttribute("id", "grpStructureTools"),
            new XAttribute("label", "Structure Tools"),
            Elem("splitButton",
                new XAttribute("id", $"split{spec.AppTag}CopySmiles"),
                new XAttribute("size", "large"),
                Button("btnCopySmiles", "Copy SMILES", "Copy", "OnCopySmiles",
                    screentip: spec.CopySmilesScreentip, supertip: spec.CopySmilesSupertip),
                Elem("menu",
                    new XAttribute("id", $"menu{spec.AppTag}CopySmilesMore"),
                    Button($"btn{spec.AppTag}CopyInchi", "Copy InChI", "SignatureLineInsert", "OnCopyInchi",
                        screentip: "Copy IUPAC InChI",
                        supertip: spec.CopyInchiSupertip),
                    Button($"btn{spec.AppTag}CopyInchiKey", "Copy InChIKey", "FilePermission", "OnCopyInchiKey",
                        screentip: "Copy Standard InChIKey (27-char)",
                        supertip: spec.CopyInchiKeySupertip))),
            Elem("splitButton",
                new XAttribute("id", $"split{spec.AppTag}CopySvg"),
                new XAttribute("size", "large"),
                Button(spec.CopySvgBtnId, "Copy SVG", "CopyPicture", "OnCopySvg",
                    screentip: spec.CopySvgScreentip, supertip: spec.CopySvgSupertip),
                Elem("menu",
                    new XAttribute("id", $"menu{spec.AppTag}CopySvgMore"),
                    Button($"btn{spec.AppTag}CopyCdxml", "Copy CDXML (ChemDraw)", "Copy", "OnCopyCdxml",
                        screentip: "Copy for ChemDraw (CDX + CDXML)",
                        supertip: spec.CopyCdxmlSupertip),
                    Button($"btn{spec.AppTag}CopyKet", "Copy KET (Ketcher)", "SmartArtEditIn2D", "OnCopyKet",
                        screentip: "Copy Canvas Data (KET)",
                        supertip: spec.CopyKetSupertip))),
            BuildRibbonMoleculeInfoMenu(spec.AppTag));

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

    public static XElement BuildRibbonStylesGroup(string appTag) =>
        BuildRibbonStylesGroup(StylePresetsMenuSpec.CreateStandard(appTag), appTag);

    public static XElement BuildRibbonStylesGroup(StylePresetsMenuSpec spec, string appTag = "")
    {
        var tag = !string.IsNullOrEmpty(spec.AppTag) ? spec.AppTag : appTag;
        var groupId = !string.IsNullOrEmpty(spec.GroupId) ? spec.GroupId : "grpStyles";
        var standardId = !string.IsNullOrEmpty(spec.StandardBtnId) ? spec.StandardBtnId : $"btn{tag}StylePresetStandard";
        var acsId = !string.IsNullOrEmpty(spec.AcsBtnId) ? spec.AcsBtnId : $"btn{tag}StylePresetAcs";
        var acsColorId = !string.IsNullOrEmpty(spec.AcsColorBtnId) ? spec.AcsColorBtnId : $"btn{tag}StylePresetAcsColor";
        var patentId = !string.IsNullOrEmpty(spec.PatentBtnId) ? spec.PatentBtnId : $"btn{tag}StylePresetPatent";
        var textbookId = !string.IsNullOrEmpty(spec.TextbookBtnId) ? spec.TextbookBtnId : $"btn{tag}StylePresetTextbook";
        var expandedId = !string.IsNullOrEmpty(spec.ExpandedBtnId) ? spec.ExpandedBtnId : $"btn{tag}StylePresetExpanded";
        var slideId = !string.IsNullOrEmpty(spec.SlideBtnId) ? spec.SlideBtnId : $"btn{tag}StylePresetSlide";
        var darkMonoId = !string.IsNullOrEmpty(spec.DarkMonoBtnId) ? spec.DarkMonoBtnId : $"btn{tag}StylePresetDarkMono";
        var darkId = !string.IsNullOrEmpty(spec.DarkBtnId) ? spec.DarkBtnId : $"btn{tag}StylePresetDark";

        return Elem("group",
            new XAttribute("id", groupId),
            new XAttribute("label", "Styles"),
            CustomStructureButton($"btn{tag}OpenStyleEditor", "Customize Style", "style-customize-32", "OnOpenStyleEditor", "large",
                screentip: spec.Screentip, supertip: spec.Supertip),
            Elem("box",
                new XAttribute("id", $"box{tag}StylesCol1"),
                new XAttribute("boxStyle", "vertical"),
                CompactIconButton(standardId, "Standard Color", "standard", "OnStylePresetStandard",
                    "Standard Color",
                    "Applies the default CPK color palette on a transparent background (resets style preset tokens)."),
                CompactIconButton(acsId, "ACS Journal (1996 B&W)", "acs", "OnStylePresetAcs",
                    "ACS Journal (1996 B&W)",
                    "Applies crisp black-and-white ACS Document 1996 journal proportions (preset=acs)."),
                CompactIconButton(acsColorId, "ACS Journal (1996 Color)", "acs-color", "OnStylePresetAcsColor",
                    "ACS Journal (1996 Color)",
                    "Applies ACS Document 1996 proportions with CPK heteroatom colors for theses, TOCs, and color journals (preset=acs-color).")),
            Elem("box",
                new XAttribute("id", $"box{tag}StylesCol2"),
                new XAttribute("boxStyle", "vertical"),
                CompactIconButton(patentId, "Patent (Bold B&W)", "patent", "OnStylePresetPatent",
                    "Patent (Bold B&W)",
                    "Applies bold black-and-white patent drawing strokes with terminal methyl labels (preset=patent)."),
                CompactIconButton(textbookId, "Textbook (All-C Color)", "textbook", "OnStylePresetTextbook",
                    "Textbook (All-C Color)",
                    "Displays explicit carbon labels (CH3/CH2/CH/C) in CPK color for textbooks and lecture notes (preset=textbook)."),
                CompactIconButton(expandedId, "Exam / Expanded (Full H B&W)", "expanded", "OnStylePresetExpanded",
                    "Exam / Expanded (Full H B&W)",
                    "Expands all carbon atoms and explicit C-H bonds in bold black-and-white for exams and worksheets (preset=expanded).")),
            Elem("box",
                new XAttribute("id", $"box{tag}StylesCol3"),
                new XAttribute("boxStyle", "vertical"),
                CompactIconButton(slideId, "Presentation (Bold Color)", "slide", "OnStylePresetSlide",
                    "Presentation (Bold Color)",
                    "Applies bold high-contrast CPK strokes suited for light slides and posters (preset=slide)."),
                CompactIconButton(darkId, "Dark Slide (Pastel Color)", "dark", "OnStylePresetDark",
                    "Dark Slide (Pastel Color)",
                    "Applies pastel CPK colors with white carbon bonds on a transparent background for dark slides (preset=dark)."),
                CompactIconButton(darkMonoId, "Dark Slide (Pure White)", "dark-mono", "OnStylePresetDarkMono",
                    "Dark Slide (Pure White)",
                    "Applies pure white monochrome strokes on a transparent background for dark slides and projectors (preset=dark-mono).")));
    }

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
        Button(ketBtnId, "Copy Canvas Data (KET)", "SmartArtEditIn2D", "OnCopyKet")
    ];

    public static XElement BuildObjectContextMenu(ContextMenuSpec spec) =>
        BuildStandardContextMenu(spec, new XAttribute("insertBeforeMso", "Cut"));

    public static XElement BuildTextOrTableContextMenu(ContextMenuSpec spec) =>
        BuildStandardContextMenu(spec, new XAttribute("insertAfterMso", "PasteGalleryMini"));

    private static XElement BuildStandardContextMenu(ContextMenuSpec spec, XAttribute anchor)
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
            new XAttribute("tag", "struct-menu-16"),
            new XAttribute("getImage", "GetStructureRibbonImage"),
            new XAttribute(anchor),
            CustomStructureButton($"{spec.BtnPrefix}Insert", "Insert / Edit Structure...", "struct-float-16", "OnInsertMolecule"),
            Button($"{spec.BtnPrefix}InsertMolstar", "3D Structure (Mol*)...", "Insert3DModelFromFile", "OnInsertMolstar"),
            Button($"{spec.BtnPrefix}PasteStructure", "Paste Structure", "Paste", "OnPasteStructure"),
            Separator($"{spec.SepPrefix}SubCopy")
        };
        menuChildren.AddRange(copyButtons);
        menuChildren.Add(Separator($"{spec.SepPrefix}SubInfo"));
        menuChildren.Add(BuildContextMoleculeInfoMenu(spec.InfoMenuId, spec.InfoPrefix));
        menuChildren.Add(Separator($"{spec.SepPrefix}SubStyle"));
        menuChildren.Add(CustomStructureButton($"{spec.BtnPrefix}EditStyle", "Edit Style...", "style-customize-16", "OnOpenStyleEditor"));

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
                new XAttribute("tag", "struct-menu-16"),
                new XAttribute("getImage", "GetStructureRibbonImage"),
                new XAttribute(anchor),
                CustomStructureButton("btnContextPptFrameInsert", "Insert / Edit Structure...", "struct-float-16", "OnInsertMolecule"),
                Button("btnContextPptFrameInsertMolstar", "3D Structure (Mol*)...", "Insert3DModelFromFile", "OnInsertMolstar"),
                Button("btnContextPptFramePasteStructure", "Paste Structure", "Paste", "OnPasteStructure")),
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
            new XAttribute("tag", "struct-menu-16"),
            new XAttribute("getImage", "GetStructureRibbonImage"),
            new XAttribute(anchor),
            CustomStructureButton($"{spec.InsertBtnPrefix}InsertMolecule", "Insert / Edit In-cell...", "struct-incell-16", "OnInsertCellFormula"),
            CustomStructureButton($"{spec.InsertBtnPrefix}InsertFloating2D", "Insert / Edit Float...", "struct-float-16", "OnInsertFloating2D"),
            Button(spec.InsertMolstarBtnId, "3D Structure (Mol*)...", "Insert3DModelFromFile", "OnInsertMolstar"),
            Button(spec.PasteStructureBtnId, "Paste Structure", "Paste", "OnPasteStructure"),
            Separator($"{spec.SepPrefix}SubCopy")
        };
        menuChildren.AddRange(copyButtons);
        menuChildren.Add(Separator($"{spec.SepPrefix}SubInfo"));
        menuChildren.Add(BuildContextMoleculeInfoMenu(spec.InfoMenuId, spec.InfoPrefix));
        menuChildren.Add(Separator($"{spec.SepPrefix}SubStyle"));
        menuChildren.Add(CustomStructureButton($"{spec.CopyBtnPrefix}EditStyleCell", "Edit Style...", "style-customize-16", "OnOpenStyleEditor"));

        return Elem("contextMenu",
            new XAttribute("idMso", spec.ContextMenuIdMso),
            Separator(spec.PreSeparatorId, new XAttribute(anchor)),
            Elem("menu", menuChildren.ToArray()),
            Separator(spec.TrailingSeparatorId, new XAttribute(anchor)));
    }
}
