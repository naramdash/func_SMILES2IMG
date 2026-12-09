using System;
using System.Collections.Generic;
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
    private string? _savingPresentationKey;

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
            pptEvents.NewPresentation += OnNewPresentation;
            pptEvents.AfterNewPresentation += OnNewPresentation;
            pptEvents.PresentationOpen += OnPresentationOpen;
            pptEvents.AfterPresentationOpen += OnPresentationOpen;
            pptEvents.WindowActivate += OnWindowActivate;
            pptEvents.PresentationBeforeSave += OnPresentationBeforeSave;
            pptEvents.PresentationSave += OnPresentationSave;
            pptEvents.PresentationCloseFinal += OnPresentationCloseFinal;
            NetworkPolicyManager.RegisterActiveDocumentProvider(GetActivePresentationContext);

            // PowerPoint's native WindowBeforeDoubleClick event does not fire for shapes/pictures in Normal view.
            // Install an in-process thread-level mouse hook on the slide viewport that defers modal editor calls cleanly.
            mouseHook = new ThreadMouseDoubleClickHook(TryPrepareDoubleClickAction, "mdiClass", "paneClassDC");
            SyncAllOpenPresentations(showOpenToastForSavedActive: true);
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
            NetworkPolicyManager.RegisterActiveDocumentProvider(null);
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
                try { pptEvents.WindowBeforeDoubleClick -= PowerPointStructureManager.OnWindowBeforeDoubleClick; } catch { }
                try { pptEvents.NewPresentation -= OnNewPresentation; } catch { }
                try { pptEvents.AfterNewPresentation -= OnNewPresentation; } catch { }
                try { pptEvents.PresentationOpen -= OnPresentationOpen; } catch { }
                try { pptEvents.AfterPresentationOpen -= OnPresentationOpen; } catch { }
                try { pptEvents.WindowActivate -= OnWindowActivate; } catch { }
                try { pptEvents.PresentationBeforeSave -= OnPresentationBeforeSave; } catch { }
                try { pptEvents.PresentationSave -= OnPresentationSave; } catch { }
                try { pptEvents.PresentationCloseFinal -= OnPresentationCloseFinal; } catch { }
                pptEvents = null;
            }
            _savingPresentationKey = null;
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
    public void OnStartupComplete(ref Array custom) => SyncAllOpenPresentations(showOpenToastForSavedActive: true);
    public void OnBeginShutdown(ref Array custom) { }

    private static string GetPresentationKey(MSPowerPoint.Presentation pres)
    {
        try
        {
            var full = pres.FullName;
            if (!string.IsNullOrWhiteSpace(full)) return full;
        }
        catch { }
        try { return pres.Name ?? ""; }
        catch { return ""; }
    }

    private static string GetPresentationDisplayName(MSPowerPoint.Presentation pres)
    {
        try
        {
            var name = pres.Name;
            if (!string.IsNullOrWhiteSpace(name)) return name;
        }
        catch { }
        return GetPresentationKey(pres);
    }

    private ActiveDocumentContext? GetActivePresentationContext()
    {
        try
        {
            if (pptApp == null || pptApp.Presentations.Count == 0) return null;
            var pres = pptApp.ActivePresentation;
            if (pres == null) return null;
            var key = GetPresentationKey(pres);
            if (string.IsNullOrWhiteSpace(key)) return null;
            return new ActiveDocumentContext(key, GetPresentationDisplayName(pres), pres);
        }
        catch
        {
            return null;
        }
    }

    private List<string> CollectOpenPresentationKeys(string? excludeKey = null)
    {
        var keys = new List<string>();
        try
        {
            if (pptApp == null) return keys;
            foreach (MSPowerPoint.Presentation pres in pptApp.Presentations)
            {
                var key = GetPresentationKey(pres);
                if (!string.IsNullOrWhiteSpace(key) &&
                    (excludeKey == null || !string.Equals(key, excludeKey, StringComparison.OrdinalIgnoreCase)))
                {
                    keys.Add(key);
                }
            }
        }
        catch { }
        return keys;
    }

    private void SyncAllOpenPresentations(bool showOpenToastForSavedActive)
    {
        try
        {
            if (pptApp == null) return;
            var openKeys = new List<string>();
            MSPowerPoint.Presentation? activePres = null;
            string? activeKey = null;
            try
            {
                if (pptApp.Presentations.Count > 0)
                {
                    activePres = pptApp.ActivePresentation;
                    if (activePres != null) activeKey = GetPresentationKey(activePres);
                }
            }
            catch { }

            foreach (MSPowerPoint.Presentation pres in pptApp.Presentations)
            {
                var key = GetPresentationKey(pres);
                if (string.IsNullOrWhiteSpace(key)) continue;
                openKeys.Add(key);

                if (!string.Equals(key, activeKey, StringComparison.OrdinalIgnoreCase))
                {
                    var saved = NetworkPolicyManager.LoadFromCustomXmlParts(pres);
                    NetworkPolicyManager.RegisterDocumentState(key, saved ?? false);
                }
            }

            NetworkPolicyManager.PruneClosedDocuments(openKeys);

            if (activePres != null && !string.IsNullOrWhiteSpace(activeKey))
            {
                var saved = NetworkPolicyManager.LoadFromCustomXmlParts(activePres);
                bool hasDiskPath = false;
                try { hasDiskPath = !string.IsNullOrWhiteSpace(activePres.Path); } catch { }
                NetworkPolicyManager.ActivateDocument(
                    activeKey!,
                    GetPresentationDisplayName(activePres),
                    storedOnlineState: saved ?? false,
                    forceReplaceState: false,
                    showOpenToastIfOnline: showOpenToastForSavedActive && hasDiskPath && saved == true);
            }
            else
            {
                NetworkPolicyManager.SetNoActiveDocument();
            }
        }
        catch { }
    }

    private void OnNewPresentation(MSPowerPoint.Presentation pres)
    {
        try
        {
            if (pres == null) return;
            NetworkPolicyManager.PruneClosedDocuments(CollectOpenPresentationKeys());
            NetworkPolicyManager.ActivateDocument(
                GetPresentationKey(pres),
                GetPresentationDisplayName(pres),
                storedOnlineState: false,
                forceReplaceState: true,
                showOpenToastIfOnline: false);
        }
        catch { }
    }

    private void OnPresentationOpen(MSPowerPoint.Presentation pres)
    {
        try
        {
            if (pres == null) return;
            NetworkPolicyManager.PruneClosedDocuments(CollectOpenPresentationKeys());
            var saved = NetworkPolicyManager.LoadFromCustomXmlParts(pres);
            NetworkPolicyManager.ActivateDocument(
                GetPresentationKey(pres),
                GetPresentationDisplayName(pres),
                storedOnlineState: saved ?? false,
                forceReplaceState: true,
                showOpenToastIfOnline: saved == true);
        }
        catch { }
    }

    private void OnWindowActivate(MSPowerPoint.Presentation pres, MSPowerPoint.DocumentWindow wn)
    {
        try
        {
            if (pres == null) return;
            NetworkPolicyManager.PruneClosedDocuments(CollectOpenPresentationKeys());
            var saved = NetworkPolicyManager.LoadFromCustomXmlParts(pres);
            NetworkPolicyManager.ActivateDocument(
                GetPresentationKey(pres),
                GetPresentationDisplayName(pres),
                storedOnlineState: saved,
                forceReplaceState: false,
                showOpenToastIfOnline: false);
        }
        catch { }
    }

    private void OnPresentationBeforeSave(MSPowerPoint.Presentation pres, ref bool cancel)
    {
        try
        {
            if (pres != null)
                _savingPresentationKey = GetPresentationKey(pres);
        }
        catch { }
    }

    private void OnPresentationSave(MSPowerPoint.Presentation pres)
    {
        try
        {
            if (pres == null) return;
            var newKey = GetPresentationKey(pres);
            var newName = GetPresentationDisplayName(pres);
            if (!string.IsNullOrWhiteSpace(_savingPresentationKey) &&
                !string.Equals(_savingPresentationKey, newKey, StringComparison.OrdinalIgnoreCase))
            {
                NetworkPolicyManager.RenameDocumentState(_savingPresentationKey, newKey, newName);
            }
            var saved = NetworkPolicyManager.LoadFromCustomXmlParts(pres);
            NetworkPolicyManager.ActivateDocument(
                newKey,
                newName,
                storedOnlineState: saved,
                forceReplaceState: false,
                showOpenToastIfOnline: false);
        }
        catch { }
        finally
        {
            _savingPresentationKey = null;
        }
    }

    private void OnPresentationCloseFinal(MSPowerPoint.Presentation pres)
    {
        try
        {
            var closingKey = pres != null ? GetPresentationKey(pres) : null;
            if (!string.IsNullOrWhiteSpace(closingKey))
                NetworkPolicyManager.RemoveDocumentState(closingKey);

            var remainingKeys = CollectOpenPresentationKeys(excludeKey: closingKey);
            NetworkPolicyManager.PruneClosedDocuments(remainingKeys);
            if (remainingKeys.Count == 0)
            {
                NetworkPolicyManager.SetNoActiveDocument();
                return;
            }

            if (pptApp != null)
            {
                foreach (MSPowerPoint.Presentation candidate in pptApp.Presentations)
                {
                    var key = GetPresentationKey(candidate);
                    if (string.IsNullOrWhiteSpace(key) ||
                        string.Equals(key, closingKey, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }
                    var saved = NetworkPolicyManager.LoadFromCustomXmlParts(candidate);
                    NetworkPolicyManager.ActivateDocument(
                        key,
                        GetPresentationDisplayName(candidate),
                        storedOnlineState: saved,
                        forceReplaceState: false,
                        showOpenToastIfOnline: false);
                    break;
                }
            }
        }
        catch { }
    }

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
                    quickInsertSupertip: "Convert selected TextBox or clipboard SMILES, InChI, CDXML, KET, or chemical names/CAS (e.g. Aspirin) directly into a molecular structure image without opening the editor."),
                RibbonXmlBuilder.BuildRibbonStructureToolsGroup(new StructureToolsGroupSpec
                {
                    AppTag = "Ppt",
                    CopySmilesScreentip = "Copy SMILES of Selected Molecule",
                    CopySmilesSupertip = "Extract SMILES string from the selected molecule and copy it to the clipboard.",
                    CopyInchiSupertip = "Extract or convert the selected molecular structure into an IUPAC InChI string and copy to clipboard.",
                    CopyCdxmlSupertip = "Converts the selected molecular structure or reaction into ChemDraw XML (CDXML) and copies it to the clipboard.",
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
        SyncAllOpenPresentations(showOpenToastForSavedActive: true);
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

            NetworkPolicyManager.SetOnlineLookupEnabled(pressed, out bool persistedToFile);
            try { _ribbon?.InvalidateControl(RibbonXmlBuilder.OnlineLookupToggleId); } catch { }

            if (pressed)
            {
                Smiles2Img.UI.MoleculeNotification.NotifyInfo(
                    "Online Lookup: ON",
                    persistedToFile
                        ? "Saved in this presentation — PubChem & Mol* lookups enabled"
                        : "Enabled for this session — PubChem & Mol* lookups active");
            }
            else
            {
                Smiles2Img.UI.MoleculeNotification.NotifyWarning(
                    "Online Lookup: OFF",
                    "Offline Mode active for this presentation (external lookups blocked)");
            }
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
    public void OnCopyCdxml(IRibbonControl control) => RunSafe(PowerPointStructureManager.CopySelectedMoleculeCdxml);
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
