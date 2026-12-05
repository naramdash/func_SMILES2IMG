using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Smiles2Img.Rendering;
using Smiles2Img.Network;
using Smiles2Img.Editors;
using Smiles2Img.UI;
using Smiles2Img.Office;
using Smiles2Img.Office.Com;
using MSPowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace Smiles2Img.PowerPoint;

[ComVisible(true)]
[Guid("A755973C-21FB-494A-A3C5-086AFFB7C2AC")]
[ProgId("Smiles2Img.PowerPoint.AddIn")]
[ClassInterface(ClassInterfaceType.AutoDual)]
public class PowerPointAddIn : IDTExtensibility2, IRibbonExtensibility
{
    private MSPowerPoint.Application? pptApp;
    private MSPowerPoint.EApplication_Event? pptEvents;
    private object? addInInst;
    private ThreadMouseDoubleClickHook? mouseHook;
    private bool isEditing = false;
    private IRibbonUI? _ribbon;
    private Control? _uiMarshalControl;
    private bool _policySubscribed;

    public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
    {
        try
        {
            pptApp = (MSPowerPoint.Application)Application;
            addInInst = AddInInst;
            try
            {
                if (AddInInst != null)
                    ((dynamic)AddInInst).Object = this;
            }
            catch { }
            var asmDir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location) ?? "";
            NativeIndigo.Initialize(asmDir);

            pptEvents = (MSPowerPoint.EApplication_Event)pptApp;
            pptEvents.WindowBeforeDoubleClick += PowerPointStructureManager.OnWindowBeforeDoubleClick;

            // PowerPoint's native WindowBeforeDoubleClick event does not fire for shapes/pictures in Normal view.
            // Install an in-process thread-level mouse hook on the slide viewport that defers modal editor calls cleanly.
            mouseHook = new ThreadMouseDoubleClickHook(TryPrepareDoubleClickAction, "mdiClass", "paneClassDC");
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("Failed to initialize func_SMILES2IMG:\n" + ex.Message);
        }
    }

    public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
    {
        try
        {
            if (_policySubscribed)
            {
                _policySubscribed = false;
                NetworkPolicyManager.PolicyChanged -= OnNetworkPolicyChanged;
            }
            try { _uiMarshalControl?.Dispose(); } catch { }
            _uiMarshalControl = null;
            _ribbon = null;
            try { PooledWebView2DialogForm.DisposeAllPooled(); } catch { }
            try { Smiles2Img.Network.PubChemResolver.FlushDirtyCaches(); } catch { }

            mouseHook?.Dispose();
            mouseHook = null;

            if (pptEvents != null)
            {
                pptEvents.WindowBeforeDoubleClick -= PowerPointStructureManager.OnWindowBeforeDoubleClick;
                pptEvents = null;
            }
            if (addInInst != null)
            {
                try { ((dynamic)addInInst).Object = null; } catch { }
                try { if (Marshal.IsComObject(addInInst)) Marshal.ReleaseComObject(addInInst); } catch { }
                addInInst = null;
            }
            if (pptApp != null)
            {
                try { if (Marshal.IsComObject(pptApp)) Marshal.ReleaseComObject(pptApp); } catch { }
                pptApp = null;
            }
        }
        catch { }
    }

    private Action? TryPrepareDoubleClickAction()
    {
        if (isEditing || pptApp == null) return null;
        try
        {
            var sel = pptApp.ActiveWindow?.Selection;
            if (sel != null && sel.Type == MSPowerPoint.PpSelectionType.ppSelectionShapes && sel.ShapeRange.Count > 0)
            {
                var targetShape = sel.ShapeRange[1];
                var structStr = PowerPointStructureManager.ExtractStructure(targetShape);
                if (!string.IsNullOrEmpty(structStr))
                {
                    var app = pptApp;
                    var isMolstar = StructureMetadata.IsMolstar(targetShape.AlternativeText, targetShape.Title);
                    return () =>
                    {
                        if (isEditing) return;
                        isEditing = true;
                        try
                        {
                            if (isMolstar)
                                PowerPointStructureManager.EditSelectedMolstar(app, targetShape);
                            else
                                PowerPointStructureManager.EditSelectedMolecule(app, targetShape);
                        }
                        finally
                        {
                            isEditing = false;
                        }
                    };
                }
            }
        }
        catch { }
        return null;
    }

    public void OnAddInsUpdate(ref Array custom) { }
    public void OnStartupComplete(ref Array custom) { }
    public void OnBeginShutdown(ref Array custom) { }

    public bool ExecuteRibbonAction(string actionName)
    {
        var method = GetType().GetMethod(actionName, BindingFlags.Public | BindingFlags.Instance);
        if (method == null) return false;
        method.Invoke(this, new object?[] { null });
        return true;
    }

    public bool ExecuteRibbonToggleAction(string actionName, bool pressed)
    {
        var method = GetType().GetMethod(actionName, BindingFlags.Public | BindingFlags.Instance);
        if (method == null) return false;
        method.Invoke(this, new object?[] { null, pressed });
        return true;
    }

    public bool IsOnlineLookupEnabled() => NetworkPolicyManager.IsOnlineEnabled;
    public string GetOnlineLookupRibbonLabel() => NetworkPolicyManager.GetRibbonLabel();

    public string GetCustomUI(string RibbonID)
    {
        return RibbonXmlBuilder.BuildCustomUiDocument(
            onLoad: "OnRibbonLoad",
            tabGroups:
            [
                RibbonXmlBuilder.BuildOfficeInsertGroup(
                    insertSupertip: "Open Ketcher web editor to draw chemical structures and insert into the current slide.",
                    molstarScreentip: "Mol* 3D Molecular Viewer",
                    molstarSupertip: "Open Mol* 3D Web Viewer to visualize macromolecules, load PDB structures, and insert 2D pictures or interactive 3D models into the active slide.",
                    quickInsertScreentip: "Paste Structure from TextBox or Clipboard",
                    quickInsertSupertip: "Convert selected TextBox or clipboard SMILES, InChI, KET, or chemical names/CAS (e.g. Aspirin) directly into a molecular structure image without opening the editor."),
                RibbonXmlBuilder.BuildRibbonStructureToolsGroup(new StructureToolsGroupSpec
                {
                    AppTag = "Ppt",
                    CopySmilesScreentip = "Copy SMILES of Selected Molecule",
                    CopySmilesSupertip = "Extract SMILES string from the selected molecule and copy it to the clipboard.",
                    CopyInchiSupertip = "Extract or convert the selected molecular structure into an IUPAC InChI string and copy to clipboard.",
                    CopyKetSupertip = "Extracts or converts the selected molecule image into native Ketcher JSON (KET) and copies it to the clipboard.",
                    CopySvgBtnId = "btnPptCopySvg",
                    CopySvgScreentip = "Copy Vector Graphic (SVG)",
                    CopySvgSupertip = "Renders the selected molecule as a scalable vector graphic (SVG) and copies it to the clipboard for Illustrator or Inkscape.",
                    BatchStyle = new BatchStyleMenuSpec
                    {
                        MenuId = "menuRibbonPptBatchStyle",
                        Screentip = "Batch Style Normalizer",
                        Supertip = "Convert all molecule images in the active presentation to a unified publication style (Color, B&W, White BG, or Dark Mode).",
                        ColorBtnId = "btnPptBatchColorTrans",
                        BwBtnId = "btnPptBatchBw",
                        WhiteBgBtnId = "btnPptBatchWhiteBg",
                        DarkBtnId = "btnPptBatchDark"
                    }
                }),
                RibbonXmlBuilder.BuildRibbonNetworkGroup("grpPptNetwork"),
                RibbonXmlBuilder.BuildRibbonAboutGroup("grpPptAbout", "btnPptOpenDocs", "btnPptAbout", "PowerPoint")
            ],
            contextMenus:
            [
                RibbonXmlBuilder.BuildObjectContextMenu(new ContextMenuSpec
                {
                    ContextMenuIdMso = "ContextMenuPicture",
                    MenuId = "menuContextPptPicture",
                    BtnPrefix = "btnContextPptPicture",
                    SepPrefix = "sepContextPptPicture",
                    InfoMenuId = "menuContextPptPictureMoleculeInfo",
                    InfoPrefix = "PptPicture",
                    OuterSeparatorId = "sepContextPptPicture"
                }),
                RibbonXmlBuilder.BuildObjectContextMenu(new ContextMenuSpec
                {
                    ContextMenuIdMso = "ContextMenuShape",
                    MenuId = "menuContextPptShape",
                    BtnPrefix = "btnContextPptShape",
                    SepPrefix = "sepContextPptShape",
                    InfoMenuId = "menuContextPptShapeMoleculeInfo",
                    InfoPrefix = "PptShape",
                    OuterSeparatorId = "sepContextPptShape"
                }),
                RibbonXmlBuilder.BuildPptFrameContextMenu(),
                RibbonXmlBuilder.BuildTextOrTableContextMenu(new ContextMenuSpec
                {
                    ContextMenuIdMso = "ContextMenuText",
                    MenuId = "menuContextPptText",
                    BtnPrefix = "btnContextPptText",
                    SepPrefix = "sepContextPptText",
                    InfoMenuId = "menuContextPptTextMoleculeInfo",
                    InfoPrefix = "PptText",
                    OuterSeparatorId = "sepContextPptText"
                }),
                RibbonXmlBuilder.BuildTextOrTableContextMenu(new ContextMenuSpec
                {
                    ContextMenuIdMso = "ContextMenuTable",
                    MenuId = "menuContextPptTable",
                    BtnPrefix = "btnContextPptTable",
                    SepPrefix = "sepContextPptTable",
                    InfoMenuId = "menuContextPptTableMoleculeInfo",
                    InfoPrefix = "PptTable",
                    OuterSeparatorId = "sepContextPptTable"
                })
            ]);
    }

    public void OnRibbonLoad(IRibbonUI ribbonUI)
    {
        _ribbon = ribbonUI;
        try
        {
            if (_uiMarshalControl == null)
            {
                _uiMarshalControl = new Control();
                _ = _uiMarshalControl.Handle;
            }
        }
        catch { }

        NetworkPolicyManager.EnsureWatcherStarted();
        if (!_policySubscribed)
        {
            _policySubscribed = true;
            NetworkPolicyManager.PolicyChanged += OnNetworkPolicyChanged;
        }
    }

    private void OnNetworkPolicyChanged(bool isOnlineNow, bool transitionedToOnline)
    {
        void InvalidateToggle()
        {
            try { _ribbon?.InvalidateControl(RibbonXmlBuilder.OnlineLookupToggleId); } catch { }
        }

        try
        {
            var marshal = _uiMarshalControl;
            if (marshal != null && !marshal.IsDisposed && marshal.IsHandleCreated && marshal.InvokeRequired)
            {
                marshal.BeginInvoke((Action)InvalidateToggle);
                return;
            }
        }
        catch { }
        InvalidateToggle();
    }

    public bool GetOnlineLookupPressed(IRibbonControl control) => NetworkPolicyManager.IsOnlineEnabled;
    public bool GetOnlineLookupEnabled(IRibbonControl control) => !NetworkPolicyManager.IsPolicyLocked;
    public string GetOnlineLookupLabel(IRibbonControl control) => NetworkPolicyManager.GetRibbonLabel();
    public string GetOnlineLookupScreentip(IRibbonControl control) => NetworkPolicyManager.GetRibbonScreentip();
    public string GetOnlineLookupSupertip(IRibbonControl control) => NetworkPolicyManager.GetRibbonSupertip();

    public void OnToggleOnlineLookup(IRibbonControl control, bool pressed)
    {
        try
        {
            if (NetworkPolicyManager.IsPolicyLocked)
            {
                try { _ribbon?.InvalidateControl(RibbonXmlBuilder.OnlineLookupToggleId); } catch { }
                Smiles2Img.UI.MoleculeNotification.NotifyWarning("Online Lookup Locked", NetworkPolicyManager.PolicyLockReason);
                return;
            }

            NetworkPolicyManager.SetOnlineLookupEnabled(pressed);
            try { _ribbon?.InvalidateControl(RibbonXmlBuilder.OnlineLookupToggleId); } catch { }

            if (pressed)
                Smiles2Img.UI.MoleculeNotification.NotifyCopied("Online Lookup ON", "PubChem & Mol* remote lookups enabled");
            else
                Smiles2Img.UI.MoleculeNotification.NotifyWarning("Online Lookup OFF", "Offline Mode active (external lookups blocked)");
        }
        catch (Exception ex)
        {
            DiagnosticLog.Error("PowerPointAddIn", "Online Lookup toggle error: " + ex.Message);
        }
    }

    private void RunSafe(Action<MSPowerPoint.Application> action)
    {
        if (pptApp == null) return;
        try { action(pptApp); }
        catch (Exception ex) { DiagnosticLog.Error("PowerPointAddIn", "Ribbon error: " + ex.Message); }
    }

    public void OnInsertMolecule(IRibbonControl control) => RunSafe(PowerPointStructureManager.InsertMolecule);
    public void OnQuickInsert(IRibbonControl control) => RunSafe(PowerPointStructureManager.QuickInsertFromClipboard);
    public void OnCopySmiles(IRibbonControl control) => RunSafe(PowerPointStructureManager.CopySelectedMoleculeSmiles);
    public void OnCopyInchi(IRibbonControl control) => RunSafe(PowerPointStructureManager.CopySelectedMoleculeInchi);
    public void OnCopyKet(IRibbonControl control) => RunSafe(PowerPointStructureManager.CopySelectedMoleculeKet);
    public void OnCopySvg(IRibbonControl control) => RunSafe(PowerPointStructureManager.CopySelectedMoleculeSvg);

    public void OnBatchStyleColorTrans(IRibbonControl control) => RunSafe(a => PowerPointStructureManager.ApplyBatchStyle(a, BatchStylePresets.ColorTrans));
    public void OnBatchStyleBw(IRibbonControl control) => RunSafe(a => PowerPointStructureManager.ApplyBatchStyle(a, BatchStylePresets.Bw));
    public void OnBatchStyleWhiteBg(IRibbonControl control) => RunSafe(a => PowerPointStructureManager.ApplyBatchStyle(a, BatchStylePresets.WhiteBg));
    public void OnBatchStyleDark(IRibbonControl control) => RunSafe(a => PowerPointStructureManager.ApplyBatchStyle(a, BatchStylePresets.Dark));

    public void OnCopyMoleculeInfo(IRibbonControl control) => RunSafe(PowerPointStructureManager.CopySelectedMoleculeInfo);
    public void OnCopySubstanceName(IRibbonControl control) => RunSafe(PowerPointStructureManager.CopySelectedSubstanceName);
    public void OnCopyFormula(IRibbonControl control) => RunSafe(PowerPointStructureManager.CopySelectedFormula);
    public void OnCopyMolecularWeight(IRibbonControl control) => RunSafe(PowerPointStructureManager.CopySelectedMolecularWeight);
    public void OnCopyInchiKey(IRibbonControl control) => RunSafe(PowerPointStructureManager.CopySelectedInchiKey);
    public void OnCopyAllSummary(IRibbonControl control) => RunSafe(PowerPointStructureManager.CopySelectedAllSummary);
    public void OnCopyMultiLine(IRibbonControl control) => RunSafe(PowerPointStructureManager.CopySelectedMultiLine);
    public void OnCopyTsvRow(IRibbonControl control) => RunSafe(PowerPointStructureManager.CopySelectedTsvRow);
    public void OnCopyMarkdown(IRibbonControl control) => RunSafe(PowerPointStructureManager.CopySelectedMarkdown);
    public void OnInsertMolstar(IRibbonControl control) => RunSafe(PowerPointStructureManager.InsertMolstarStructure);

    public void OnOpenDocs(IRibbonControl control)
        => DialogHelper.OpenUrl(AboutDialog.GetDocsUrl("PowerPoint"));

    public void OnAbout(IRibbonControl control)
    {
        IntPtr hwnd = IntPtr.Zero;
        try
        {
            if (pptApp != null)
                hwnd = (IntPtr)pptApp.HWND;
        }
        catch { }
        DialogHelper.ShowAbout(hwnd, "PowerPoint");
    }
}
