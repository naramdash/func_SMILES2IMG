using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;
using Smiles2Img.Rendering;

namespace Smiles2Img.UI;

public sealed class ContextMenuSpec
{
    public string ContextMenuIdMso { get; set; } = "";
    public string MenuId { get; set; } = "";
    public string BtnPrefix { get; set; } = "";
    public string SepPrefix { get; set; } = "";
    public string OuterSeparatorId { get; set; } = "";

    public static ContextMenuSpec CreateStandard(string contextMenuIdMso, string appTag, string targetTag) => new()
    {
        ContextMenuIdMso = contextMenuIdMso,
        MenuId = $"menuContext{appTag}{targetTag}",
        BtnPrefix = $"btnContext{appTag}{targetTag}",
        SepPrefix = $"sepContext{appTag}{targetTag}",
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
        string copySmilesSupertip = "Copy SMILES from the selected molecule.",
        string copyInchiSupertip = "Extract or convert the selected molecular structure into an IUPAC InChI string and copy to clipboard.",
        string copyInchiKeySupertip = "Extract or convert the selected molecular structure into a 27-character Standard InChIKey hash and copy to clipboard.",
        string copyCdxmlSupertip = "Converts the selected molecular structure or reaction into native binary ChemDraw CDX + CDXML so you can press Ctrl+V directly in ChemDraw (and still paste CDXML text in editors).",
        string copyKetSupertip = "Extracts or converts the selected molecule image into native Ketcher JSON (KET) and copies it to the clipboard.",
        string copySvgScreentip = "Copy Scalable Vector Graphics (SVG)",
        string copySvgSupertip = "Renders the selected molecule or reaction into crisp vector SVG and copies it to the clipboard for Office 365, Illustrator, Inkscape, or HTML.") =>
        Elem("group",
            new XAttribute("id", "grpStructureTools"),
            new XAttribute("label", "Structure Tools"),
            Elem("splitButton",
                new XAttribute("id", $"split{appTag}CopySmiles"),
                new XAttribute("size", "large"),
                Button("btnCopySmiles", "Copy SMILES", "Copy", "OnCopySmiles",
                    screentip: copySmilesScreentip,
                    supertip: copySmilesSupertip + " Click the arrow for InChI, InChIKey, CAS Number, ChemDraw CDXML, and Ketcher KET."),
                Elem("menu",
                    new XAttribute("id", $"menu{appTag}CopySmilesMore"),
                    Button($"btn{appTag}CopyInchi", "Copy InChI", "SignatureLineInsert", "OnCopyInchi",
                        screentip: "Copy IUPAC InChI",
                        supertip: copyInchiSupertip),
                    Button($"btn{appTag}CopyInchiKey", "Copy InChIKey", "FilePermission", "OnCopyInchiKey",
                        screentip: "Copy Standard InChIKey (27-char)",
                        supertip: copyInchiKeySupertip),
                    MakeCopyCasButton($"btn{appTag}CopyCas"),
                    Button($"btn{appTag}CopyCdxml", "Copy CDXML (ChemDraw)", "Copy", "OnCopyCdxml",
                        screentip: "Copy for ChemDraw (CDX + CDXML)",
                        supertip: copyCdxmlSupertip),
                    Button($"btn{appTag}CopyKet", "Copy KET (Ketcher)", "SmartArtEditIn2D", "OnCopyKet",
                        screentip: "Copy Canvas Data (KET)",
                        supertip: copyKetSupertip))),
            Elem("splitButton",
                new XAttribute("id", $"split{appTag}CopyPng"),
                new XAttribute("size", "large"),
                MakeCopyImageButton($"btn{appTag}CopyImage", ribbon: true),
                Elem("menu",
                    new XAttribute("id", $"menu{appTag}CopyPngMore"),
                    Button(copySvgBtnId ?? $"btn{appTag}CopySvg", "Copy Vector SVG", "CopyPicture", "OnCopySvg",
                        screentip: copySvgScreentip, supertip: copySvgSupertip))),
            MakeMoleculeInfoButton($"btnRibbon{appTag}MoleculeInfo", large: true));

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

    private static XElement MakeMoleculeInfoButton(string id, bool large = false) =>
        Button(id, large ? "Molecule Info" : "Molecule Info...", "FileProperties", "OnCopyMoleculeInfo",
            size: large ? "large" : null,
            screentip: "Open Molecule Info",
            supertip: "View molecule properties, copy individual values or a summary, and optionally look up missing identifiers.");

    private static XElement MakeCopyCasButton(string id) =>
        Button(id, "Copy CAS Number", "GroupTaskProperties", "OnCopyCas",
            screentip: "Copy CAS Registry Number",
            supertip: "Copy a CAS number from local data or look it up on PubChem when Online Lookup is allowed.");

    private static XElement MakeCopyImageButton(string id, bool ribbon = false) =>
        Button(id, ribbon ? "Copy PNG" : "Copy Image (PNG)", "CopyPicture", "OnCopyImage",
            screentip: "Copy Transparent PNG",
            supertip: ribbon
                ? "Copy the selected structure as a transparent PNG. Click the arrow for vector SVG."
                : "Copy the selected structure as a transparent PNG with its current style and highlights.");

    public static XElement BuildRibbonStylesGroup(string appTag)
    {
        var groupItems = new List<object>
        {
            new XAttribute("id", "grpStyles"),
            new XAttribute("label", "Styles"),
            CustomStructureButton($"btn{appTag}OpenStyleEditor", "Customize Style", "style-customize-32", "OnOpenStyleEditor", "large",
                screentip: "Customize Style (Live Preview)",
                supertip: "Opens the live-preview Style Editor to customize presets, bond thickness, theme, carbon labels, background, rotation, and substructure highlighting.")
        };

        for (int col = 0; col < 3; col++)
        {
            var colItems = new List<object>
            {
                new XAttribute("id", $"box{appTag}StylesCol{col + 1}"),
                new XAttribute("boxStyle", "vertical")
            };
            foreach (var preset in StylePresetRegistry.QuickPresets.Where(p => p.RibbonColumn == col))
            {
                colItems.Add(CompactIconButton(
                    id: $"btn{appTag}{preset.RibbonButtonSuffix}",
                    label: preset.MenuLabel,
                    tag: preset.RibbonTag,
                    onAction: preset.RibbonOnAction,
                    screentip: preset.MenuLabel,
                    supertip: preset.RibbonSupertip));
            }
            groupItems.Add(Elem("box", colItems.ToArray()));
        }

        return Elem("group", groupItems.ToArray());
    }

    private static XElement[] BuildContextStructureCopyButtons(string prefix, string suffix = "") =>
    [
        Button($"{prefix}CopySmiles{suffix}", "Copy SMILES", "Copy", "OnCopySmiles"),
        Button($"{prefix}CopyInchi{suffix}", "Copy InChI", "SignatureLineInsert", "OnCopyInchi"),
        Button($"{prefix}CopyInchiKey{suffix}", "Copy InChIKey", "FilePermission", "OnCopyInchiKey"),
        MakeCopyCasButton($"{prefix}CopyCas{suffix}"),
        MakeCopyImageButton($"{prefix}CopyImage{suffix}"),
        Button($"{prefix}CopySvg{suffix}", "Copy Vector SVG", "CopyPicture", "OnCopySvg"),
        Button($"{prefix}CopyCdxml{suffix}", "Copy CDXML (ChemDraw)", "Copy", "OnCopyCdxml"),
        Button($"{prefix}CopyKet{suffix}", "Copy Canvas Data (KET)", "SmartArtEditIn2D", "OnCopyKet")
    ];

    public static XElement BuildObjectContextMenu(ContextMenuSpec spec) =>
        BuildStandardContextMenu(spec, new XAttribute("insertBeforeMso", "Cut"));

    public static XElement BuildTextOrTableContextMenu(ContextMenuSpec spec) =>
        BuildStandardContextMenu(spec, new XAttribute("insertAfterMso", "PasteGalleryMini"));

    private static XElement BuildStandardContextMenu(ContextMenuSpec spec, XAttribute anchor)
        => BuildChemicalContextMenuCore(
            contextMenuIdMso: spec.ContextMenuIdMso,
            menuId: spec.MenuId,
            anchor: anchor,
            insertButtons:
            [
                CustomStructureButton($"{spec.BtnPrefix}Insert", "Insert / Edit Structure...", "struct-float-16", "OnInsertMolecule"),
                Button($"{spec.BtnPrefix}InsertMolstar", "3D Structure (Mol*)...", "Insert3DModelFromFile", "OnInsertMolstar"),
                Button($"{spec.BtnPrefix}PasteStructure", "Paste Structure", "Paste", "OnPasteStructure")
            ],
            sepPrefix: spec.SepPrefix,
            copyButtons: BuildContextStructureCopyButtons(spec.BtnPrefix),
            infoBtnId: $"{spec.BtnPrefix}MoleculeInfo",
            editStyleBtnId: $"{spec.BtnPrefix}EditStyle",
            preSeparatorId: null,
            trailingSeparatorId: spec.OuterSeparatorId);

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
        => BuildChemicalContextMenuCore(
            contextMenuIdMso: spec.ContextMenuIdMso,
            menuId: spec.MenuId,
            anchor: new XAttribute("insertAfterMso", "PasteGalleryMini"),
            insertButtons:
            [
                CustomStructureButton($"{spec.InsertBtnPrefix}InsertMolecule", "Insert / Edit In-cell...", "struct-incell-16", "OnInsertCellFormula"),
                CustomStructureButton($"{spec.InsertBtnPrefix}InsertFloating2D", "Insert / Edit Float...", "struct-float-16", "OnInsertFloating2D"),
                Button(spec.InsertMolstarBtnId, "3D Structure (Mol*)...", "Insert3DModelFromFile", "OnInsertMolstar"),
                Button(spec.PasteStructureBtnId, "Paste Structure", "Paste", "OnPasteStructure")
            ],
            sepPrefix: spec.SepPrefix,
            copyButtons: BuildContextStructureCopyButtons(spec.CopyBtnPrefix, "Cell"),
            infoBtnId: $"{spec.CopyBtnPrefix}MoleculeInfoCell",
            editStyleBtnId: $"{spec.CopyBtnPrefix}EditStyleCell",
            preSeparatorId: spec.PreSeparatorId,
            trailingSeparatorId: spec.TrailingSeparatorId);

    private static XElement BuildChemicalContextMenuCore(
        string contextMenuIdMso,
        string menuId,
        XAttribute anchor,
        XElement[] insertButtons,
        string sepPrefix,
        XElement[] copyButtons,
        string infoBtnId,
        string editStyleBtnId,
        string? preSeparatorId,
        string trailingSeparatorId)
    {
        var menuChildren = new List<object>
        {
            new XAttribute("id", menuId),
            new XAttribute("label", "Chemical Structure"),
            new XAttribute("tag", "struct-menu-16"),
            new XAttribute("getImage", "GetStructureRibbonImage"),
            new XAttribute(anchor)
        };
        menuChildren.AddRange(insertButtons);
        menuChildren.Add(Separator($"{sepPrefix}SubCopy"));
        menuChildren.AddRange(copyButtons);
        menuChildren.Add(Separator($"{sepPrefix}SubInfo"));
        menuChildren.Add(MakeMoleculeInfoButton(infoBtnId));
        menuChildren.Add(Separator($"{sepPrefix}SubStyle"));
        menuChildren.Add(CustomStructureButton(editStyleBtnId, "Edit Style...", "style-customize-16", "OnOpenStyleEditor"));

        return Elem("contextMenu",
            new XAttribute("idMso", contextMenuIdMso),
            string.IsNullOrEmpty(preSeparatorId) ? null : Separator(preSeparatorId!, new XAttribute(anchor)),
            Elem("menu", menuChildren.ToArray()),
            Separator(trailingSeparatorId, new XAttribute(anchor)));
    }
}
