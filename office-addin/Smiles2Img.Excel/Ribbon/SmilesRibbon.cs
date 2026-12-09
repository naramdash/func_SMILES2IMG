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
                RibbonXmlBuilder.BuildExcelInsertGroup(),
                RibbonXmlBuilder.BuildRibbonStructureToolsGroup(new StructureToolsGroupSpec
                {
                    AppTag = "Excel",
                    CopySmilesScreentip = "Copy Canonical SMILES",
                    CopySmilesSupertip = "Extracts and copies canonical SMILES from the selected formula cell or molecule image to the clipboard.",
                    CopyInchiSupertip = "Extracts and copies IUPAC InChI string from the selected formula cell or molecule image to the clipboard.",
                    CopyCdxmlSupertip = "Converts the selected formula cell or molecule image into ChemDraw XML (CDXML) and copies it to the clipboard.",
                    CopyKetSupertip = "Extracts or converts the selected formula cell or molecule image into native Ketcher JSON (KET) and copies it to the clipboard.",
                    CopySvgBtnId = "btnCopySvg",
                    CopySvgScreentip = "Copy Scalable Vector Graphics (SVG)",
                    CopySvgSupertip = "Renders the selected molecule or reaction into crisp vector SVG and copies it to the clipboard for Office 365, Illustrator, Inkscape, or HTML.",
                    BatchStyle = new BatchStyleMenuSpec
                    {
                        MenuId = "menuRibbonExcelBatchStyle",
                        Screentip = "Batch Normalize Molecule Styles",
                        Supertip = "Convert all molecular structures on the active worksheet to a unified style preset.",
                        ColorBtnId = "btnBatchStyleColorTrans",
                        BwBtnId = "btnBatchStyleBw",
                        WhiteBgBtnId = "btnBatchStyleWhiteBg",
                        DarkBtnId = "btnBatchStyleDark"
                    }
                }),
                RibbonXmlBuilder.BuildExcelDiagnosticsGroup(),
                RibbonXmlBuilder.BuildRibbonNetworkGroup("grpExcelNetwork"),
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
                    QuickInsertBtnId = "btnContextQuickInsertCell",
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
                    QuickInsertBtnId = "btnContextListQuickInsertCell",
                    SepPrefix = "sepContextList",
                    CopyBtnPrefix = "btnContextList",
                    InfoMenuId = "menuContextExcelListMoleculeInfo",
                    InfoPrefix = "List",
                    TrailingSeparatorId = "sepContextListMolecule"
                }),
                RibbonXmlBuilder.BuildObjectContextMenu(new ContextMenuSpec
                {
                    ContextMenuIdMso = "ContextMenuPicture",
                    MenuId = "menuContextExcelPicture",
                    BtnPrefix = "btnContextPicture",
                    SepPrefix = "sepContextExcelPicture",
                    InfoMenuId = "menuContextPictureExcelMoleculeInfo",
                    InfoPrefix = "Pic",
                    OuterSeparatorId = "sepContextPicMolecule"
                }),
                RibbonXmlBuilder.BuildObjectContextMenu(new ContextMenuSpec
                {
                    ContextMenuIdMso = "ContextMenuShape",
                    MenuId = "menuContextExcelShape",
                    BtnPrefix = "btnContextShape",
                    SepPrefix = "sepContextExcelShape",
                    InfoMenuId = "menuContextShapeExcelMoleculeInfo",
                    InfoPrefix = "Shape",
                    OuterSeparatorId = "sepContextShapeMolecule"
                })
            ]);
    }

    private static void RunMacroSafe(Action action)
    {
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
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
        => RunMacroSafe(() => KetcherEditor.OpenKetcherCommand());

    public void OnInsertInchiMolecule(IRibbonControl control)
        => RunMacroSafe(() => KetcherEditor.OpenKetcherInchiCommand());

    public void OnQuickInsert(IRibbonControl control)
        => RunMacroSafe(() => KetcherEditor.QuickInsertCommand());

    public void OnCopySmiles(IRibbonControl control)
        => RunDirectSafe(() => KetcherEditor.CopySelectedMoleculeSmilesCommand());

    public void OnCopyInchi(IRibbonControl control)
        => RunDirectSafe(() => KetcherEditor.CopySelectedMoleculeInchiCommand());

    public void OnCopyCdxml(IRibbonControl control)
        => RunDirectSafe(() => KetcherEditor.CopySelectedMoleculeCdxmlCommand());

    public void OnCopyKet(IRibbonControl control)
        => RunDirectSafe(() => KetcherEditor.CopySelectedMoleculeKetCommand());

    public void OnCopySvg(IRibbonControl control)
        => RunDirectSafe(() => KetcherEditor.CopySelectedMoleculeSvgCommand());

    public void OnBatchStyleColorTrans(IRibbonControl control)
        => RunMacroSafe(() => KetcherEditor.BatchStyleColorTransCommand());

    public void OnBatchStyleBw(IRibbonControl control)
        => RunMacroSafe(() => KetcherEditor.BatchStyleBwCommand());

    public void OnBatchStyleWhiteBg(IRibbonControl control)
        => RunMacroSafe(() => KetcherEditor.BatchStyleWhiteBgCommand());

    public void OnBatchStyleDark(IRibbonControl control)
        => RunMacroSafe(() => KetcherEditor.BatchStyleDarkCommand());

    public void OnCopyMoleculeInfo(IRibbonControl control)
        => RunDirectSafe(() => KetcherEditor.CopySelectedMoleculeInfoCommand());

    public void OnCopySubstanceName(IRibbonControl control)
        => RunDirectSafe(() => KetcherEditor.CopySelectedSubstanceNameCommand());

    public void OnCopyFormula(IRibbonControl control)
        => RunDirectSafe(() => KetcherEditor.CopySelectedFormulaCommand());

    public void OnCopyMolecularWeight(IRibbonControl control)
        => RunDirectSafe(() => KetcherEditor.CopySelectedMolecularWeightCommand());

    public void OnCopyInchiKey(IRibbonControl control)
        => RunDirectSafe(() => KetcherEditor.CopySelectedInchiKeyCommand());

    public void OnCopyAllSummary(IRibbonControl control)
        => RunDirectSafe(() => KetcherEditor.CopySelectedAllSummaryCommand());

    public void OnCopyTsvRow(IRibbonControl control)
        => RunDirectSafe(() => KetcherEditor.CopySelectedTsvRowCommand());

    public void OnCopyMultiLine(IRibbonControl control)
        => RunDirectSafe(() => KetcherEditor.CopySelectedMultiLineCommand());

    public void OnCopyMarkdown(IRibbonControl control)
        => RunDirectSafe(() => KetcherEditor.CopySelectedMarkdownCommand());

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
    {
        RunDirectSafe(() =>
        {
            if (NetworkPolicyManager.IsPolicyLocked)
            {
                try { _ribbon?.InvalidateControl(RibbonXmlBuilder.OnlineLookupToggleId); } catch { }
                MoleculeNotification.NotifyWarning("Online Lookup Locked", NetworkPolicyManager.PolicyLockReason);
                return;
            }

            NetworkPolicyManager.SetOnlineLookupEnabled(pressed, out bool persistedToFile);
            try { _ribbon?.InvalidateControl(RibbonXmlBuilder.OnlineLookupToggleId); } catch { }

            if (pressed)
            {
                MoleculeNotification.NotifyInfo(
                    "Online Lookup: ON",
                    persistedToFile
                        ? "Saved in this workbook — PubChem & Mol* lookups enabled"
                        : "Enabled for this session — PubChem & Mol* lookups active");
            }
            else
            {
                MoleculeNotification.NotifyWarning(
                    "Online Lookup: OFF",
                    "Offline Mode active for this workbook (external lookups blocked)");
            }
        });
    }

    public void OnOpenDocs(IRibbonControl control)
        => RunDirectSafe(() => DialogHelper.OpenUrl(AboutDialog.GetDocsUrl("Excel")));

    public void OnAbout(IRibbonControl control)
        => RunMacroSafe(() => DialogHelper.ShowAbout(ExcelDnaUtil.WindowHandle, "Excel"));
}
