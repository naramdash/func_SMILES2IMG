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
using MSWord = Microsoft.Office.Interop.Word;

namespace Smiles2Img.Word;

[ComVisible(true)]
[Guid("41A5C1F0-559A-46E0-B9C0-8B35A0F1D910")]
[ProgId("Smiles2Img.Word.AddIn")]
[ClassInterface(ClassInterfaceType.AutoDual)]
public class WordAddIn : IDTExtensibility2, IRibbonExtensibility
{
    private MSWord.Application? wordApp;
    private MSWord.ApplicationEvents4_Event? wordEvents;
    private object? addInInst;
    private ThreadMouseDoubleClickHook? mouseHook;
    private IRibbonUI? _ribbon;
    private Control? _uiMarshalControl;
    private bool _policySubscribed;

    public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
    {
        try
        {
            wordApp = (MSWord.Application)Application;
            addInInst = AddInInst;
            try
            {
                if (AddInInst != null)
                    ((dynamic)AddInInst).Object = this;
            }
            catch { }
            var asmDir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location) ?? "";
            NativeIndigo.Initialize(asmDir);

            wordEvents = (MSWord.ApplicationEvents4_Event)wordApp;
            wordEvents.WindowBeforeDoubleClick += WordStructureManager.OnWindowBeforeDoubleClick;
            mouseHook = new ThreadMouseDoubleClickHook(() =>
                wordApp != null ? WordStructureManager.TryPrepareFloatingDoubleClickAction(wordApp) : null, "_WwG");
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

            if (wordEvents != null)
            {
                wordEvents.WindowBeforeDoubleClick -= WordStructureManager.OnWindowBeforeDoubleClick;
                wordEvents = null;
            }
            if (addInInst != null)
            {
                try { ((dynamic)addInInst).Object = null; } catch { }
                try { if (Marshal.IsComObject(addInInst)) Marshal.ReleaseComObject(addInInst); } catch { }
                addInInst = null;
            }
            if (wordApp != null)
            {
                try { if (Marshal.IsComObject(wordApp)) Marshal.ReleaseComObject(wordApp); } catch { }
                wordApp = null;
            }
        }
        catch { }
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
                    insertSupertip: "Open Ketcher web editor to draw chemical structures and insert into the document.",
                    molstarScreentip: "Mol* 3D Macromolecular Viewer",
                    molstarSupertip: "Open Mol* 3D viewer to render macromolecular structures (PDB/AlphaFold/CIF/SDF) as interactive 3D models or publication images.",
                    quickInsertScreentip: "Paste Structure from Selection or Clipboard",
                    quickInsertSupertip: "Convert highlighted or clipboard SMILES, InChI, KET, or chemical names/CAS (e.g. Aspirin) directly into a molecular structure image without opening the editor."),
                RibbonXmlBuilder.BuildRibbonStructureToolsGroup(new StructureToolsGroupSpec
                {
                    AppTag = "Word",
                    CopySmilesScreentip = "Copy SMILES of Selected Molecule",
                    CopySmilesSupertip = "Extract SMILES string from the selected molecule and copy it to the clipboard.",
                    CopyInchiSupertip = "Extract or convert the selected molecular structure into an IUPAC InChI string and copy to clipboard.",
                    CopyKetSupertip = "Extracts or converts the selected molecule image into native Ketcher JSON (KET) and copies it to the clipboard.",
                    CopySvgBtnId = "btnWordCopySvg",
                    CopySvgScreentip = "Copy Scalable Vector Graphics (SVG)",
                    CopySvgSupertip = "Renders the selected molecule or reaction into crisp vector SVG and copies it to the clipboard for Office 365, Illustrator, Inkscape, or HTML.",
                    BatchStyle = new BatchStyleMenuSpec
                    {
                        MenuId = "menuRibbonWordBatchStyle",
                        Screentip = "Batch Normalize Document Molecule Styles",
                        Supertip = "Convert all molecular structures in the active Word document to a unified style preset.",
                        ColorBtnId = "btnWordBatchStyleColorTrans",
                        BwBtnId = "btnWordBatchStyleBw",
                        WhiteBgBtnId = "btnWordBatchStyleWhiteBg",
                        DarkBtnId = "btnWordBatchStyleDark"
                    }
                }),
                RibbonXmlBuilder.BuildRibbonNetworkGroup("grpWordNetwork"),
                RibbonXmlBuilder.BuildRibbonAboutGroup("grpWordAbout", "btnWordOpenDocs", "btnWordAbout", "Word")
            ],
            contextMenus:
            [
                RibbonXmlBuilder.BuildObjectContextMenu(new ContextMenuSpec
                {
                    ContextMenuIdMso = "ContextMenuInlinePicture",
                    MenuId = "menuContextWordInline",
                    BtnPrefix = "btnContextInline",
                    SepPrefix = "sepContextWordInline",
                    InfoMenuId = "menuContextInlineMoleculeInfo",
                    InfoPrefix = "Inline",
                    OuterSeparatorId = "sepContextInline"
                }),
                RibbonXmlBuilder.BuildObjectContextMenu(new ContextMenuSpec
                {
                    ContextMenuIdMso = "ContextMenuPicture",
                    MenuId = "menuContextWordPicture",
                    BtnPrefix = "btnContextPicture",
                    SepPrefix = "sepContextWordPicture",
                    InfoMenuId = "menuContextPictureMoleculeInfo",
                    InfoPrefix = "Picture",
                    OuterSeparatorId = "sepContextPicture"
                }),
                RibbonXmlBuilder.BuildObjectContextMenu(new ContextMenuSpec
                {
                    ContextMenuIdMso = "ContextMenuShape",
                    MenuId = "menuContextWordShape",
                    BtnPrefix = "btnContextShape",
                    SepPrefix = "sepContextWordShape",
                    InfoMenuId = "menuContextShapeMoleculeInfo",
                    InfoPrefix = "Shape",
                    OuterSeparatorId = "sepContextShape"
                }),
                RibbonXmlBuilder.BuildTextOrTableContextMenu(new ContextMenuSpec
                {
                    ContextMenuIdMso = "ContextMenuText",
                    MenuId = "menuContextWordText",
                    BtnPrefix = "btnContextText",
                    SepPrefix = "sepContextWordText",
                    InfoMenuId = "menuContextWordTextMoleculeInfo",
                    InfoPrefix = "Text",
                    OuterSeparatorId = "sepContextText"
                }),
                RibbonXmlBuilder.BuildTextOrTableContextMenu(new ContextMenuSpec
                {
                    ContextMenuIdMso = "ContextMenuTable",
                    MenuId = "menuContextWordTable",
                    BtnPrefix = "btnContextTable",
                    SepPrefix = "sepContextWordTable",
                    InfoMenuId = "menuContextWordTableMoleculeInfo",
                    InfoPrefix = "Table",
                    OuterSeparatorId = "sepContextTable"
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
            DiagnosticLog.Error("WordAddIn", "Online Lookup toggle error: " + ex.Message);
        }
    }

    private void RunSafe(Action<MSWord.Application> action)
    {
        if (wordApp == null) return;
        try { action(wordApp); }
        catch (Exception ex) { DiagnosticLog.Error("WordAddIn", "Ribbon error: " + ex.Message); }
    }

    public void OnInsertMolecule(IRibbonControl control) => RunSafe(WordStructureManager.InsertMolecule);
    public void OnInsertMolstar(IRibbonControl control) => RunSafe(WordStructureManager.InsertMolstarStructure);
    public void OnQuickInsert(IRibbonControl control) => RunSafe(WordStructureManager.QuickInsertFromSelectionOrClipboard);
    public void OnCopySmiles(IRibbonControl control) => RunSafe(WordStructureManager.CopySelectedMoleculeSmiles);
    public void OnCopyInchi(IRibbonControl control) => RunSafe(WordStructureManager.CopySelectedMoleculeInchi);
    public void OnCopyKet(IRibbonControl control) => RunSafe(WordStructureManager.CopySelectedMoleculeKet);
    public void OnCopySvg(IRibbonControl control) => RunSafe(WordStructureManager.CopySelectedMoleculeSvg);

    public void OnBatchStyleColorTrans(IRibbonControl control) => RunSafe(a => WordStructureManager.ApplyBatchStyle(a, BatchStylePresets.ColorTrans));
    public void OnBatchStyleBw(IRibbonControl control) => RunSafe(a => WordStructureManager.ApplyBatchStyle(a, BatchStylePresets.Bw));
    public void OnBatchStyleWhiteBg(IRibbonControl control) => RunSafe(a => WordStructureManager.ApplyBatchStyle(a, BatchStylePresets.WhiteBg));
    public void OnBatchStyleDark(IRibbonControl control) => RunSafe(a => WordStructureManager.ApplyBatchStyle(a, BatchStylePresets.Dark));

    public void OnCopyMoleculeInfo(IRibbonControl control) => RunSafe(WordStructureManager.CopySelectedMoleculeInfo);
    public void OnCopySubstanceName(IRibbonControl control) => RunSafe(WordStructureManager.CopySelectedSubstanceName);
    public void OnCopyFormula(IRibbonControl control) => RunSafe(WordStructureManager.CopySelectedFormula);
    public void OnCopyMolecularWeight(IRibbonControl control) => RunSafe(WordStructureManager.CopySelectedMolecularWeight);
    public void OnCopyInchiKey(IRibbonControl control) => RunSafe(WordStructureManager.CopySelectedInchiKey);
    public void OnCopyAllSummary(IRibbonControl control) => RunSafe(WordStructureManager.CopySelectedAllSummary);
    public void OnCopyMultiLine(IRibbonControl control) => RunSafe(WordStructureManager.CopySelectedMultiLine);
    public void OnCopyTsvRow(IRibbonControl control) => RunSafe(WordStructureManager.CopySelectedTsvRow);
    public void OnCopyMarkdown(IRibbonControl control) => RunSafe(WordStructureManager.CopySelectedMarkdown);

    public void OnOpenDocs(IRibbonControl control)
        => DialogHelper.OpenUrl(AboutDialog.GetDocsUrl("Word"));

    public void OnAbout(IRibbonControl control)
    {
        IntPtr hwnd = IntPtr.Zero;
        try
        {
            if (wordApp?.ActiveWindow != null)
                hwnd = (IntPtr)wordApp.ActiveWindow.Hwnd;
        }
        catch { }
        DialogHelper.ShowAbout(hwnd, "Word");
    }
}
