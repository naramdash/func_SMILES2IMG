using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using ExcelDna.Integration;
using ExcelDna.Integration.CustomUI;
using ExcelDna.Logging;
using Smiles2Img.Network;
using Smiles2Img.UI;
using Smiles2Img.Office;
using Smiles2Img.Excel.Images;
using Smiles2Img.Excel.Editors;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel.Ribbon;

[ComVisible(true)]
public class SmilesRibbon : ExcelRibbon
{
    private static SmilesRibbon? _activeInstance;
    private IRibbonUI? _ribbon;

    public SmilesRibbon()
    {
        FriendlyName = "func_SMILES2IMG (Ribbon UI)";
        Description = "Chemical structure Ribbon UI, Ketcher 2D editor, Mol* 3D viewer, and molecular property tools for Excel.";
    }

    public override string GetCustomUI(string RibbonID)
    {
        return RibbonXmlBuilder.BuildCustomUiDocument(
            onLoad: "OnRibbonLoad",
            tabGroups:
            [
                RibbonXmlBuilder.BuildOfficeInsertGroup(
                    insertScreentip: "Insert / Edit In-cell Structure (=SMILES2IMG)",
                    insertSupertip: "Opens Ketcher 2D to insert =SMILES2IMG(...) into an empty cell, edit a =SMILES2IMG / SMILES text cell in place (protecting conversion formulas such as INCHI2SMILES, NAME2SMILES, and CAS2SMILES), or fall back to a floating 2D picture for non-SMILES diagrams.",
                    molstarScreentip: "Mol* 3D Macromolecular Viewer",
                    molstarSupertip: "Opens Mol* 3D viewer to download PDB structures, visualize macromolecules, and insert interactive 3D models (.glb) or 2D images onto the worksheet.",
                    pasteStructureScreentip: "Paste Structure from Clipboard or Cell",
                    pasteStructureSupertip: "Converts active-cell, multi-cell column, or clipboard ChemDraw (CDX/CDXML), SMILES, InChI, or chemical names/CAS (e.g. Aspirin) into structure formulas (or offers Freeform 2D Picture fallback for complex KET/CDX/CDXML diagrams).",
                    splitExcelInCellAndFloat: true),
                RibbonXmlBuilder.BuildRibbonStylesGroup("Excel"),
                RibbonXmlBuilder.BuildStandardStructureToolsGroup(
                    appTag: "Excel",
                    copySvgBtnId: "btnCopySvg",
                    copySmilesScreentip: "Copy Canonical SMILES",
                    copySmilesSupertip: "Extracts and copies canonical SMILES from the selected formula cell or molecule image to the clipboard. Click the arrow for InChI and InChIKey.",
                    copyInchiSupertip: "Extracts and copies IUPAC InChI string from the selected formula cell or molecule image to the clipboard.",
                    copyInchiKeySupertip: "Extracts and copies the 27-character Standard InChIKey hash from the selected formula cell or molecule image to the clipboard.",
                    copyCdxmlSupertip: "Converts the selected formula cell or molecule image into native binary ChemDraw CDX + CDXML so you can press Ctrl+V directly in ChemDraw (and still paste CDXML text in editors).",
                    copyKetSupertip: "Extracts or converts the selected formula cell or molecule image into native Ketcher JSON (KET) and copies it to the clipboard."),
                RibbonXmlBuilder.BuildRibbonNetworkGroup("grpExcelNetwork"),
                RibbonXmlBuilder.BuildExcelDiagnosticsGroup(),
                RibbonXmlBuilder.BuildRibbonAboutGroup("grpAbout", "btnOpenDocs", "btnAbout", "Excel")
            ],
            contextMenus:
            [
                RibbonXmlBuilder.BuildExcelRangeContextMenu(new ExcelRangeContextMenuSpec
                {
                    ContextMenuIdMso = "ContextMenuCell",
                    PreSeparatorId = "sepContextCellPre",
                    MenuId = "menuContextExcelCell",
                    InsertBtnPrefix = "btnContext",
                    InsertMolstarBtnId = "btnContextInsertMolstarCell",
                    PasteStructureBtnId = "btnContextPasteStructureCell",
                    SepPrefix = "sepContextCell",
                    CopyBtnPrefix = "btnContext",
                    InfoMenuId = "menuContextExcelCellMoleculeInfo",
                    InfoPrefix = "Cell",
                    TrailingSeparatorId = "sepContextMolecule"
                }),
                RibbonXmlBuilder.BuildExcelRangeContextMenu(new ExcelRangeContextMenuSpec
                {
                    ContextMenuIdMso = "ContextMenuListRange",
                    PreSeparatorId = "sepContextListPre",
                    MenuId = "menuContextExcelList",
                    InsertBtnPrefix = "btnContextList",
                    InsertMolstarBtnId = "btnContextListInsertMolstar",
                    PasteStructureBtnId = "btnContextListPasteStructureCell",
                    SepPrefix = "sepContextList",
                    CopyBtnPrefix = "btnContextList",
                    InfoMenuId = "menuContextExcelListMoleculeInfo",
                    InfoPrefix = "List",
                    TrailingSeparatorId = "sepContextListMolecule"
                }),
                RibbonXmlBuilder.BuildObjectContextMenu(ContextMenuSpec.CreateStandard("ContextMenuPicture", "Excel", "Picture")),
                RibbonXmlBuilder.BuildObjectContextMenu(ContextMenuSpec.CreateStandard("ContextMenuShape", "Excel", "Shape"))
            ]);
    }

    public override void OnBeginShutdown(ref Array custom)
    {
        try { AddIn.Shutdown(); } catch { }
        base.OnBeginShutdown(ref custom);
    }

    public override void OnDisconnection(
        ExcelDna.Integration.Extensibility.ext_DisconnectMode RemoveMode,
        ref Array custom)
    {
        try { AddIn.Shutdown(); } catch { }
        _ribbon = null;
        base.OnDisconnection(RemoveMode, ref custom);
    }

    private static void RunMacroSafe(Action action)
    {
        if (!AddIn.IsOpen) return;
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            if (!AddIn.IsOpen) return;
            try
            {
                action();
            }
            catch (Exception ex)
            {
                DiagnosticLog.Error("SmilesRibbon", "Macro execution error: " + ex.Message);
            }
        });
    }

    private static void RunDirectSafe(Action action)
    {
        try
        {
            action();
        }
        catch (Exception ex)
        {
            DiagnosticLog.Error("SmilesRibbon", "Direct UI execution error: " + ex.Message);
        }
    }

    public void OnInsertMolecule(IRibbonControl control)
        => RunMacroSafe(() => ExcelStructureManager.OpenKetcherCommand());

    public void OnInsertCellFormula(IRibbonControl control)
        => RunMacroSafe(() => ExcelStructureManager.OpenCellFormulaKetcherCommand());

    public void OnInsertFloating2D(IRibbonControl control)
        => RunMacroSafe(() => ExcelStructureManager.OpenFloating2DKetcherCommand());

    public void OnPasteStructure(IRibbonControl control)
        => RunMacroSafe(() => ExcelStructureManager.PasteStructureCommand());

    public void OnCopySmiles(IRibbonControl control)
        => RunDirectSafe(() => ExcelStructureManager.CopySelectedMoleculeSmilesCommand());

    public void OnCopyInchi(IRibbonControl control)
        => RunDirectSafe(() => ExcelStructureManager.CopySelectedMoleculeInchiCommand());

    public void OnCopyCdxml(IRibbonControl control)
        => RunDirectSafe(() => ExcelStructureManager.CopySelectedMoleculeCdxmlCommand());

    public void OnCopyKet(IRibbonControl control)
        => RunDirectSafe(() => ExcelStructureManager.CopySelectedMoleculeKetCommand());

    public void OnCopySvg(IRibbonControl control)
        => RunDirectSafe(() => ExcelStructureManager.CopySelectedMoleculeSvgCommand());

    public void OnOpenStyleEditor(IRibbonControl control)
        => RunMacroSafe(() => ExcelStructureManager.OpenStyleEditorCommand());

    public object? GetStylePresetImage(IRibbonControl control)
        => Smiles2Img.Office.Com.RibbonPictureHelper.GetStylePresetPicture(control?.Tag, control?.Id);

    public object? GetStructureRibbonImage(IRibbonControl control)
        => Smiles2Img.Office.Com.RibbonPictureHelper.GetStructureRibbonPicture(control?.Tag, control?.Id);

    public void OnStylePresetStandard(IRibbonControl control)
        => RunMacroSafe(() => ExcelStructureManager.StylePresetStandardCommand());

    public void OnStylePresetAcs(IRibbonControl control)
        => RunMacroSafe(() => ExcelStructureManager.StylePresetAcsCommand());

    public void OnStylePresetAcsColor(IRibbonControl control)
        => RunMacroSafe(() => ExcelStructureManager.StylePresetAcsColorCommand());

    public void OnStylePresetPatent(IRibbonControl control)
        => RunMacroSafe(() => ExcelStructureManager.StylePresetPatentCommand());

    public void OnStylePresetTextbook(IRibbonControl control)
        => RunMacroSafe(() => ExcelStructureManager.StylePresetTextbookCommand());

    public void OnStylePresetExpanded(IRibbonControl control)
        => RunMacroSafe(() => ExcelStructureManager.StylePresetExpandedCommand());

    public void OnStylePresetSlide(IRibbonControl control)
        => RunMacroSafe(() => ExcelStructureManager.StylePresetSlideCommand());

    public void OnStylePresetDarkMono(IRibbonControl control)
        => RunMacroSafe(() => ExcelStructureManager.StylePresetDarkMonoCommand());

    public void OnStylePresetDark(IRibbonControl control)
        => RunMacroSafe(() => ExcelStructureManager.StylePresetDarkCommand());

    public void OnCopyMoleculeInfo(IRibbonControl control)
        => RunDirectSafe(() => ExcelStructureManager.CopySelectedMoleculeInfoCommand());

    public void OnCopySubstanceName(IRibbonControl control)
        => RunDirectSafe(() => ExcelStructureManager.CopySelectedSubstanceNameCommand());

    public void OnCopyFormula(IRibbonControl control)
        => RunDirectSafe(() => ExcelStructureManager.CopySelectedFormulaCommand());

    public void OnCopyMolecularWeight(IRibbonControl control)
        => RunDirectSafe(() => ExcelStructureManager.CopySelectedMolecularWeightCommand());

    public void OnCopyInchiKey(IRibbonControl control)
        => RunDirectSafe(() => ExcelStructureManager.CopySelectedInchiKeyCommand());

    public void OnCopyAllSummary(IRibbonControl control)
        => RunDirectSafe(() => ExcelStructureManager.CopySelectedAllSummaryCommand());

    public void OnCopyTsvRow(IRibbonControl control)
        => RunDirectSafe(() => ExcelStructureManager.CopySelectedTsvRowCommand());

    public void OnCopyMultiLine(IRibbonControl control)
        => RunDirectSafe(() => ExcelStructureManager.CopySelectedMultiLineCommand());

    public void OnCopyMarkdown(IRibbonControl control)
        => RunDirectSafe(() => ExcelStructureManager.CopySelectedMarkdownCommand());

    public void OnInsertMolstar(IRibbonControl control)
    {
        RunMacroSafe(() =>
        {
            var app = (MSExcel.Application)ExcelDnaUtil.Application;
            ExcelMolstarManager.InsertMolstarStructure(app);
        });
    }

    public void OnShowDiagnostics(IRibbonControl control)
        => RunMacroSafe(() => LogDisplay.Show());

    public void OnResetImageCache(IRibbonControl control)
        => RunMacroSafe(() => CellImages.ResetAndRebuildActiveWorkbook());

    public void OnRibbonLoad(IRibbonUI ribbonUI)
    {
        _ribbon = ribbonUI;
        _activeInstance = this;
        if (AddIn.IsOpen)
            NetworkPolicyManager.EnsureWatcherStarted();
    }

    internal static void InvalidateOnlineToggle()
    {
        try { _activeInstance?._ribbon?.InvalidateControl(RibbonXmlBuilder.OnlineLookupToggleId); } catch { }
    }

    internal static void DetachPolicySync()
    {
        _activeInstance = null;
    }

    public bool GetOnlineLookupPressed(IRibbonControl control) => NetworkPolicyManager.IsOnlineEnabled;
    public bool GetOnlineLookupEnabled(IRibbonControl control) => !NetworkPolicyManager.IsPolicyLocked;
    public string GetOnlineLookupLabel(IRibbonControl control) => NetworkPolicyManager.GetRibbonLabel();
    public string GetOnlineLookupScreentip(IRibbonControl control) => NetworkPolicyManager.GetRibbonScreentip();
    public string GetOnlineLookupSupertip(IRibbonControl control) => NetworkPolicyManager.GetRibbonSupertip();

    public void OnToggleOnlineLookup(IRibbonControl control, bool pressed)
        => RunDirectSafe(() => RibbonOnlineLookupHelper.HandleToggle(
            pressed,
            () => _ribbon?.InvalidateControl(RibbonXmlBuilder.OnlineLookupToggleId),
            "workbook",
            "SmilesRibbon"));

    public void OnOpenDocs(IRibbonControl control)
        => RunDirectSafe(() => DialogHelper.OpenUrl(AboutDialog.GetDocsUrl("Excel")));

    public void OnAbout(IRibbonControl control)
        => RunMacroSafe(() => DialogHelper.ShowAbout(ExcelDnaUtil.WindowHandle, "Excel"));
}
