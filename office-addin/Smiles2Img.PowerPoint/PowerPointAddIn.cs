using System;
using System.Collections.Generic;
using System.Reflection;
using System.Runtime.InteropServices;
using Smiles2Img.Network;
using Smiles2Img.Office;
using Smiles2Img.Office.Com;
using Smiles2Img.UI;
using MSPowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace Smiles2Img.PowerPoint;

[ComVisible(true)]
[Guid("A755973C-21FB-494A-A3C5-086AFFB7C2AC")]
[ProgId("Smiles2Img.PowerPoint.AddIn")]
[ClassInterface(ClassInterfaceType.AutoDual)]
public class PowerPointAddIn : OfficeComAddInBase
{
    private MSPowerPoint.Application? _pptApp;
    private MSPowerPoint.EApplication_Event? _pptEvents;
    private string? _savingPresentationKey;

    protected override string HostDisplayName => "PowerPoint";
    protected override string DocumentNoun => "presentation";
    protected override string LogTag => "PowerPointAddIn";
    protected override Assembly AddInAssembly => Assembly.GetExecutingAssembly();

    protected override void OnHostConnected(object application)
    {
        _pptApp = (MSPowerPoint.Application)application;
        _pptEvents = (MSPowerPoint.EApplication_Event)_pptApp;
        _pptEvents.WindowBeforeDoubleClick += PowerPointStructureManager.OnWindowBeforeDoubleClick;
        _pptEvents.NewPresentation += OnNewPresentation;
        _pptEvents.AfterNewPresentation += OnNewPresentation;
        _pptEvents.PresentationOpen += OnPresentationOpen;
        _pptEvents.AfterPresentationOpen += OnPresentationOpen;
        _pptEvents.WindowActivate += OnWindowActivate;
        _pptEvents.PresentationBeforeSave += OnPresentationBeforeSave;
        _pptEvents.PresentationSave += OnPresentationSave;
        _pptEvents.PresentationCloseFinal += OnPresentationCloseFinal;
    }

    protected override void DetachHostEvents()
    {
        if (_pptEvents != null)
        {
            try { _pptEvents.WindowBeforeDoubleClick -= PowerPointStructureManager.OnWindowBeforeDoubleClick; } catch { }
            try { _pptEvents.NewPresentation -= OnNewPresentation; } catch { }
            try { _pptEvents.AfterNewPresentation -= OnNewPresentation; } catch { }
            try { _pptEvents.PresentationOpen -= OnPresentationOpen; } catch { }
            try { _pptEvents.AfterPresentationOpen -= OnPresentationOpen; } catch { }
            try { _pptEvents.WindowActivate -= OnWindowActivate; } catch { }
            try { _pptEvents.PresentationBeforeSave -= OnPresentationBeforeSave; } catch { }
            try { _pptEvents.PresentationSave -= OnPresentationSave; } catch { }
            try { _pptEvents.PresentationCloseFinal -= OnPresentationCloseFinal; } catch { }
            _pptEvents = null;
        }
        _savingPresentationKey = null;
        _pptApp = null;
    }

    // PowerPoint's native WindowBeforeDoubleClick event does not fire for shapes/pictures in Normal view.
    // Install an in-process thread-level mouse hook on the slide viewport that defers modal editor calls cleanly.
    protected override ThreadMouseDoubleClickHook? CreateDoubleClickHook()
        => new(() => _pptApp != null ? PowerPointStructureManager.TryPrepareFloatingDoubleClickAction(_pptApp) : null, "mdiClass", "paneClassDC");

    protected override IntPtr GetHostWindowHandle()
    {
        try
        {
            if (_pptApp != null)
                return (IntPtr)_pptApp.HWND;
        }
        catch { }
        return IntPtr.Zero;
    }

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

    protected override ActiveDocumentContext? GetActiveDocumentContext()
    {
        try
        {
            if (_pptApp == null || _pptApp.Presentations.Count == 0) return null;
            var pres = _pptApp.ActivePresentation;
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
            if (_pptApp == null) return keys;
            foreach (MSPowerPoint.Presentation pres in _pptApp.Presentations)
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

    protected override void SyncAllOpenDocuments(bool showOpenToastForSavedActive)
    {
        try
        {
            if (_pptApp == null) return;
            var openPres = new List<MSPowerPoint.Presentation>();
            foreach (MSPowerPoint.Presentation pres in _pptApp.Presentations)
                openPres.Add(pres);

            MSPowerPoint.Presentation? activePres = null;
            try { if (_pptApp.Presentations.Count > 0) activePres = _pptApp.ActivePresentation; } catch { }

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

            if (_pptApp != null)
            {
                foreach (MSPowerPoint.Presentation candidate in _pptApp.Presentations)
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

    public override string GetCustomUI(string RibbonID)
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

    protected override void HandleInsertMolecule() => PowerPointStructureManager.InsertMolecule(_pptApp!);
    protected override void HandleInsertMolstar() => PowerPointStructureManager.InsertMolstarStructure(_pptApp!);
    protected override void HandlePasteStructure() => PowerPointStructureManager.PasteStructureFromClipboard(_pptApp!);
    protected override void HandleCopySmiles() => PowerPointStructureManager.CopySelectedMoleculeSmiles(_pptApp!);
    protected override void HandleCopyInchi() => PowerPointStructureManager.CopySelectedMoleculeInchi(_pptApp!);
    protected override void HandleCopyCdxml() => PowerPointStructureManager.CopySelectedMoleculeCdxml(_pptApp!);
    protected override void HandleCopyKet() => PowerPointStructureManager.CopySelectedMoleculeKet(_pptApp!);
    protected override void HandleCopySvg() => PowerPointStructureManager.CopySelectedMoleculeSvg(_pptApp!);
    protected override void HandleCopyCas() => PowerPointStructureManager.CopySelectedMoleculeCas(_pptApp!);
    protected override void HandleCopyImage() => PowerPointStructureManager.CopySelectedMoleculePng(_pptApp!);
    protected override void HandleOpenStyleEditor() => PowerPointStructureManager.OpenStyleEditor(_pptApp!);
    protected override void HandleApplyStylePreset(StylePreset preset) => PowerPointStructureManager.ApplyStylePreset(_pptApp!, preset);
    protected override void HandleCopyMoleculeInfo() => PowerPointStructureManager.CopySelectedMoleculeInfo(_pptApp!);
    protected override void HandleCopySubstanceName() => PowerPointStructureManager.CopySelectedSubstanceName(_pptApp!);
    protected override void HandleCopyFormula() => PowerPointStructureManager.CopySelectedFormula(_pptApp!);
    protected override void HandleCopyMolecularWeight() => PowerPointStructureManager.CopySelectedMolecularWeight(_pptApp!);
    protected override void HandleCopyInchiKey() => PowerPointStructureManager.CopySelectedInchiKey(_pptApp!);
    protected override void HandleCopyAllSummary() => PowerPointStructureManager.CopySelectedAllSummary(_pptApp!);
    protected override void HandleCopyMultiLine() => PowerPointStructureManager.CopySelectedMultiLine(_pptApp!);
    protected override void HandleCopyTsvRow() => PowerPointStructureManager.CopySelectedTsvRow(_pptApp!);
    protected override void HandleCopyMarkdown() => PowerPointStructureManager.CopySelectedMarkdown(_pptApp!);
}
