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
    private readonly RibbonPolicyBridge _ribbonPolicy = new();
    private string? _savingPresentationKey;
    private int _runtimeCleanedUp;

    public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
    {
        try
        {
            System.Threading.Interlocked.Exchange(ref _runtimeCleanedUp, 0);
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
            MoleculeNotification.AttachToNetworkPolicy();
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

    private void CleanupRuntimeResources()
    {
        if (System.Threading.Interlocked.Exchange(ref _runtimeCleanedUp, 1) != 0)
            return;

        try
        {
            try { mouseHook?.Dispose(); } catch { }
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

            try { _ribbonPolicy.Dispose(); } catch { }
            OfficeRuntimeShutdown.CleanupCommon();
        }
        catch { }
    }

    public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
    {
        try
        {
            CleanupRuntimeResources();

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
    public void OnBeginShutdown(ref Array custom) => CleanupRuntimeResources();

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
            var openPres = new List<MSPowerPoint.Presentation>();
            foreach (MSPowerPoint.Presentation pres in pptApp.Presentations)
                openPres.Add(pres);

            MSPowerPoint.Presentation? activePres = null;
            try { if (pptApp.Presentations.Count > 0) activePres = pptApp.ActivePresentation; } catch { }

            DocumentPolicySyncHelper.SyncAllOpen(
                openPres,
                activePres,
                getKey: GetPresentationKey,
                getDisplayName: GetPresentationDisplayName,
                hasDiskPath: pres => !string.IsNullOrWhiteSpace(pres.Path),
                showOpenToastForSavedActive: showOpenToastForSavedActive);
        }
        catch { }
    }

    private void OnNewPresentation(MSPowerPoint.Presentation pres)
    {
        try
        {
            if (pres == null) return;
            DocumentPolicySyncHelper.HandleNewDocument(CollectOpenPresentationKeys(), GetPresentationKey(pres), GetPresentationDisplayName(pres));
        }
        catch { }
    }

    private void OnPresentationOpen(MSPowerPoint.Presentation pres)
    {
        try
        {
            if (pres == null) return;
            DocumentPolicySyncHelper.HandleOpenedDocument(CollectOpenPresentationKeys(), pres, GetPresentationKey(pres), GetPresentationDisplayName(pres));
        }
        catch { }
    }

    private void OnWindowActivate(MSPowerPoint.Presentation pres, MSPowerPoint.DocumentWindow wn)
    {
        try
        {
            if (pres == null) return;
            DocumentPolicySyncHelper.HandleActivatedDocument(CollectOpenPresentationKeys(), pres, GetPresentationKey(pres), GetPresentationDisplayName(pres));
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
            DocumentPolicySyncHelper.HandleSavedDocument(pres, _savingPresentationKey, GetPresentationKey(pres), GetPresentationDisplayName(pres));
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
        => RibbonOnlineLookupHelper.TryInvokeRibbonAction(this, actionName, new object?[] { null });

    public bool ExecuteRibbonToggleAction(string actionName, bool pressed)
        => RibbonOnlineLookupHelper.TryInvokeRibbonAction(this, actionName, null, pressed);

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
                    pasteStructureScreentip: "Paste Structure from TextBox or Clipboard",
                    pasteStructureSupertip: "Convert selected TextBox or clipboard ChemDraw (CDX/CDXML), SMILES, InChI, KET, or chemical names/CAS (e.g. Aspirin) directly into a molecular structure image without opening the editor."),
                RibbonXmlBuilder.BuildRibbonStylesGroup("Ppt"),
                RibbonXmlBuilder.BuildStandardStructureToolsGroup(
                    appTag: "Ppt",
                    copySvgScreentip: "Copy Vector Graphic (SVG)",
                    copySvgSupertip: "Renders the selected molecule as a scalable vector graphic (SVG) and copies it to the clipboard for Illustrator or Inkscape."),
                RibbonXmlBuilder.BuildRibbonNetworkGroup("grpPptNetwork"),
                RibbonXmlBuilder.BuildRibbonAboutGroup("grpPptAbout", "btnPptOpenDocs", "btnPptAbout", "PowerPoint")
            ],
            contextMenus:
            [
                RibbonXmlBuilder.BuildObjectContextMenu(ContextMenuSpec.CreateStandard("ContextMenuPicture", "Ppt", "Picture")),
                RibbonXmlBuilder.BuildObjectContextMenu(ContextMenuSpec.CreateStandard("ContextMenuShape", "Ppt", "Shape")),
                RibbonXmlBuilder.BuildPptFrameContextMenu(),
                RibbonXmlBuilder.BuildTextOrTableContextMenu(ContextMenuSpec.CreateStandard("ContextMenuText", "Ppt", "Text")),
                RibbonXmlBuilder.BuildTextOrTableContextMenu(ContextMenuSpec.CreateStandard("ContextMenuTable", "Ppt", "Table"))
            ]);
    }

    public void OnRibbonLoad(IRibbonUI ribbonUI)
    {
        _ribbonPolicy.Attach(ribbonUI);
        SyncAllOpenPresentations(showOpenToastForSavedActive: true);
    }

    public bool GetOnlineLookupPressed(IRibbonControl control) => NetworkPolicyManager.IsOnlineEnabled;
    public bool GetOnlineLookupEnabled(IRibbonControl control) => !NetworkPolicyManager.IsPolicyLocked;
    public string GetOnlineLookupLabel(IRibbonControl control) => NetworkPolicyManager.GetRibbonLabel();
    public string GetOnlineLookupScreentip(IRibbonControl control) => NetworkPolicyManager.GetRibbonScreentip();
    public string GetOnlineLookupSupertip(IRibbonControl control) => NetworkPolicyManager.GetRibbonSupertip();

    public void OnToggleOnlineLookup(IRibbonControl control, bool pressed)
        => _ribbonPolicy.HandleToggle(pressed, "presentation", "PowerPointAddIn");

    private void RunSafe(Action<MSPowerPoint.Application> action)
    {
        if (pptApp == null) return;
        try { action(pptApp); }
        catch (Exception ex) { DiagnosticLog.Error("PowerPointAddIn", "Ribbon error: " + ex.Message); }
    }

    public void OnInsertMolecule(IRibbonControl control) => RunSafe(PowerPointStructureManager.InsertMolecule);
    public void OnPasteStructure(IRibbonControl control) => RunSafe(PowerPointStructureManager.PasteStructureFromClipboard);
    public void OnCopySmiles(IRibbonControl control) => RunSafe(PowerPointStructureManager.CopySelectedMoleculeSmiles);
    public void OnCopyInchi(IRibbonControl control) => RunSafe(PowerPointStructureManager.CopySelectedMoleculeInchi);
    public void OnCopyCdxml(IRibbonControl control) => RunSafe(PowerPointStructureManager.CopySelectedMoleculeCdxml);
    public void OnCopyKet(IRibbonControl control) => RunSafe(PowerPointStructureManager.CopySelectedMoleculeKet);
    public void OnCopySvg(IRibbonControl control) => RunSafe(PowerPointStructureManager.CopySelectedMoleculeSvg);

    public void OnOpenStyleEditor(IRibbonControl control) => RunSafe(PowerPointStructureManager.OpenStyleEditor);
    public object? GetStylePresetImage(IRibbonControl control) => RibbonPictureHelper.GetStylePresetPicture(control?.Tag, control?.Id);
    public object? GetStructureRibbonImage(IRibbonControl control) => RibbonPictureHelper.GetStructureRibbonPicture(control?.Tag, control?.Id);
    public void OnStylePresetStandard(IRibbonControl control) => RunSafe(a => PowerPointStructureManager.ApplyStylePreset(a, StylePresets.StandardColor));
    public void OnStylePresetAcs(IRibbonControl control) => RunSafe(a => PowerPointStructureManager.ApplyStylePreset(a, StylePresets.Acs));
    public void OnStylePresetAcsColor(IRibbonControl control) => RunSafe(a => PowerPointStructureManager.ApplyStylePreset(a, StylePresets.AcsColor));
    public void OnStylePresetPatent(IRibbonControl control) => RunSafe(a => PowerPointStructureManager.ApplyStylePreset(a, StylePresets.Patent));
    public void OnStylePresetTextbook(IRibbonControl control) => RunSafe(a => PowerPointStructureManager.ApplyStylePreset(a, StylePresets.Textbook));
    public void OnStylePresetExpanded(IRibbonControl control) => RunSafe(a => PowerPointStructureManager.ApplyStylePreset(a, StylePresets.Expanded));
    public void OnStylePresetSlide(IRibbonControl control) => RunSafe(a => PowerPointStructureManager.ApplyStylePreset(a, StylePresets.Slide));
    public void OnStylePresetDarkMono(IRibbonControl control) => RunSafe(a => PowerPointStructureManager.ApplyStylePreset(a, StylePresets.DarkMono));
    public void OnStylePresetDark(IRibbonControl control) => RunSafe(a => PowerPointStructureManager.ApplyStylePreset(a, StylePresets.Dark));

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
