using System;
using System.Collections.Generic;
using System.Reflection;
using System.Runtime.InteropServices;
using Smiles2Img.Network;
using Smiles2Img.Office;
using Smiles2Img.Office.Com;
using Smiles2Img.UI;
using MSWord = Microsoft.Office.Interop.Word;

namespace Smiles2Img.Word;

[ComVisible(true)]
[Guid("41A5C1F0-559A-46E0-B9C0-8B35A0F1D910")]
[ProgId("Smiles2Img.Word.AddIn")]
[ClassInterface(ClassInterfaceType.AutoDual)]
public class WordAddIn : OfficeComAddInBase
{
    private MSWord.Application? _wordApp;
    private MSWord.ApplicationEvents4_Event? _wordEvents;
    private string? _lastPreSaveDocKey;

    protected override string HostDisplayName => "Word";
    protected override string DocumentNoun => "document";
    protected override string LogTag => "WordAddIn";
    protected override Assembly AddInAssembly => Assembly.GetExecutingAssembly();

    protected override void OnHostConnected(object application)
    {
        _wordApp = (MSWord.Application)application;
        _wordEvents = (MSWord.ApplicationEvents4_Event)_wordApp;
        _wordEvents.WindowBeforeDoubleClick += WordStructureManager.OnWindowBeforeDoubleClick;
        _wordEvents.NewDocument += OnNewDocument;
        _wordEvents.DocumentOpen += OnDocumentOpen;
        _wordEvents.DocumentChange += OnDocumentChange;
        _wordEvents.WindowActivate += OnWindowActivate;
        _wordEvents.DocumentBeforeSave += OnDocumentBeforeSave;
    }

    protected override void DetachHostEvents()
    {
        if (_wordEvents != null)
        {
            try { _wordEvents.WindowBeforeDoubleClick -= WordStructureManager.OnWindowBeforeDoubleClick; } catch { }
            try { _wordEvents.NewDocument -= OnNewDocument; } catch { }
            try { _wordEvents.DocumentOpen -= OnDocumentOpen; } catch { }
            try { _wordEvents.DocumentChange -= OnDocumentChange; } catch { }
            try { _wordEvents.WindowActivate -= OnWindowActivate; } catch { }
            try { _wordEvents.DocumentBeforeSave -= OnDocumentBeforeSave; } catch { }
            _wordEvents = null;
        }
        _lastPreSaveDocKey = null;
        _wordApp = null;
    }

    protected override ThreadMouseDoubleClickHook? CreateDoubleClickHook()
        => new(() => _wordApp != null ? WordStructureManager.TryPrepareFloatingDoubleClickAction(_wordApp) : null, "_WwG");

    protected override IntPtr GetHostWindowHandle()
    {
        try
        {
            if (_wordApp?.ActiveWindow != null)
                return (IntPtr)_wordApp.ActiveWindow.Hwnd;
        }
        catch { }
        return IntPtr.Zero;
    }

    private static string GetDocumentKey(MSWord.Document doc)
    {
        try
        {
            var full = doc.FullName;
            if (!string.IsNullOrWhiteSpace(full)) return full;
        }
        catch { }
        try { return doc.Name ?? ""; }
        catch { return ""; }
    }

    private static string GetDocumentDisplayName(MSWord.Document doc)
    {
        try
        {
            var name = doc.Name;
            if (!string.IsNullOrWhiteSpace(name)) return name;
        }
        catch { }
        return GetDocumentKey(doc);
    }

    protected override ActiveDocumentContext? GetActiveDocumentContext()
    {
        try
        {
            if (_wordApp == null || _wordApp.Documents.Count == 0) return null;
            var doc = _wordApp.ActiveDocument;
            if (doc == null) return null;
            var key = GetDocumentKey(doc);
            if (string.IsNullOrWhiteSpace(key)) return null;
            return new ActiveDocumentContext(key, GetDocumentDisplayName(doc), doc);
        }
        catch
        {
            return null;
        }
    }

    private List<string> CollectOpenDocumentKeys()
    {
        var keys = new List<string>();
        try
        {
            if (_wordApp == null) return keys;
            foreach (MSWord.Document doc in _wordApp.Documents)
            {
                var key = GetDocumentKey(doc);
                if (!string.IsNullOrWhiteSpace(key))
                    keys.Add(key);
            }
        }
        catch { }
        return keys;
    }

    protected override void SyncAllOpenDocuments(bool showOpenToastForSavedActive)
    {
        try
        {
            if (_wordApp == null) return;
            var openDocs = new List<MSWord.Document>();
            foreach (MSWord.Document doc in _wordApp.Documents)
                openDocs.Add(doc);

            MSWord.Document? activeDoc = null;
            try { if (_wordApp.Documents.Count > 0) activeDoc = _wordApp.ActiveDocument; } catch { }

            DocumentPolicySyncHelper.SyncAllOpen(
                openDocs,
                activeDoc,
                getKey: GetDocumentKey,
                getDisplayName: GetDocumentDisplayName,
                hasDiskPath: doc => !string.IsNullOrWhiteSpace(doc.Path),
                showOpenToastForSavedActive: showOpenToastForSavedActive);
        }
        catch { }
    }

    private void OnNewDocument(MSWord.Document doc)
    {
        try
        {
            if (doc == null) return;
            DocumentPolicySyncHelper.HandleNewDocument(CollectOpenDocumentKeys(), GetDocumentKey(doc), GetDocumentDisplayName(doc));
        }
        catch { }
    }

    private void OnDocumentOpen(MSWord.Document doc)
    {
        try
        {
            if (doc == null) return;
            DocumentPolicySyncHelper.HandleOpenedDocument(CollectOpenDocumentKeys(), doc, GetDocumentKey(doc), GetDocumentDisplayName(doc));
        }
        catch { }
    }

    private void OnDocumentChange()
    {
        try
        {
            if (_wordApp == null) return;
            var openKeys = CollectOpenDocumentKeys();
            if (_wordApp.Documents.Count == 0)
            {
                NetworkPolicyManager.PruneClosedDocuments(openKeys);
                NetworkPolicyManager.SetNoActiveDocument();
                return;
            }
            var doc = _wordApp.ActiveDocument;
            if (doc == null)
            {
                NetworkPolicyManager.PruneClosedDocuments(openKeys);
                NetworkPolicyManager.SetNoActiveDocument();
                return;
            }
            DocumentPolicySyncHelper.HandleActivatedDocument(openKeys, doc, GetDocumentKey(doc), GetDocumentDisplayName(doc));
        }
        catch { }
    }

    private void OnDocumentBeforeSave(MSWord.Document doc, ref bool saveAsUI, ref bool cancel)
    {
        try
        {
            if (doc != null)
                _lastPreSaveDocKey = GetDocumentKey(doc);
        }
        catch { }
    }

    private void SyncSavedKeyIfRenamed(MSWord.Document doc)
    {
        var prevKey = _lastPreSaveDocKey;
        if (string.IsNullOrWhiteSpace(prevKey)) return;
        var currentKey = GetDocumentKey(doc);
        if (!string.IsNullOrWhiteSpace(currentKey) &&
            !string.Equals(prevKey, currentKey, StringComparison.OrdinalIgnoreCase))
        {
            _lastPreSaveDocKey = null;
            DocumentPolicySyncHelper.HandleSavedDocument(doc, prevKey, currentKey, GetDocumentDisplayName(doc));
        }
    }

    private void OnWindowActivate(MSWord.Document doc, MSWord.Window wn)
    {
        try
        {
            if (doc == null) return;
            SyncSavedKeyIfRenamed(doc);
            DocumentPolicySyncHelper.HandleActivatedDocument(CollectOpenDocumentKeys(), doc, GetDocumentKey(doc), GetDocumentDisplayName(doc));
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
                    insertSupertip: "Open Ketcher web editor to draw chemical structures and insert into the document.",
                    molstarScreentip: "Mol* 3D Macromolecular Viewer",
                    molstarSupertip: "Open Mol* 3D viewer to render macromolecular structures (PDB/AlphaFold/CIF/SDF) as interactive 3D models or publication images.",
                    pasteStructureScreentip: "Paste Structure from Selection or Clipboard",
                    pasteStructureSupertip: "Convert highlighted or clipboard ChemDraw (CDX/CDXML), SMILES, InChI, KET, or chemical names/CAS (e.g. Aspirin) directly into a molecular structure image without opening the editor."),
                RibbonXmlBuilder.BuildRibbonStylesGroup("Word"),
                RibbonXmlBuilder.BuildStandardStructureToolsGroup("Word"),
                RibbonXmlBuilder.BuildRibbonNetworkGroup("grpWordNetwork"),
                RibbonXmlBuilder.BuildRibbonAboutGroup("grpWordAbout", "btnWordOpenDocs", "btnWordAbout", "Word")
            ],
            contextMenus:
            [
                RibbonXmlBuilder.BuildObjectContextMenu(ContextMenuSpec.CreateStandard("ContextMenuInlinePicture", "Word", "Inline")),
                RibbonXmlBuilder.BuildObjectContextMenu(ContextMenuSpec.CreateStandard("ContextMenuPicture", "Word", "Picture")),
                RibbonXmlBuilder.BuildObjectContextMenu(ContextMenuSpec.CreateStandard("ContextMenuShape", "Word", "Shape")),
                RibbonXmlBuilder.BuildTextOrTableContextMenu(ContextMenuSpec.CreateStandard("ContextMenuText", "Word", "Text")),
                RibbonXmlBuilder.BuildTextOrTableContextMenu(ContextMenuSpec.CreateStandard("ContextMenuTable", "Word", "Table"))
            ]);
    }

    protected override void HandleInsertMolecule() => WordStructureManager.InsertMolecule(_wordApp!);
    protected override void HandleInsertMolstar() => WordStructureManager.InsertMolstarStructure(_wordApp!);
    protected override void HandlePasteStructure() => WordStructureManager.PasteStructureFromSelectionOrClipboard(_wordApp!);
    protected override void HandleCopySmiles() => WordStructureManager.CopySelectedMoleculeSmiles(_wordApp!);
    protected override void HandleCopyInchi() => WordStructureManager.CopySelectedMoleculeInchi(_wordApp!);
    protected override void HandleCopyCdxml() => WordStructureManager.CopySelectedMoleculeCdxml(_wordApp!);
    protected override void HandleCopyKet() => WordStructureManager.CopySelectedMoleculeKet(_wordApp!);
    protected override void HandleCopySvg() => WordStructureManager.CopySelectedMoleculeSvg(_wordApp!);
    protected override void HandleCopyCas() => WordStructureManager.CopySelectedMoleculeCas(_wordApp!);
    protected override void HandleCopyImage() => WordStructureManager.CopySelectedMoleculePng(_wordApp!);
    protected override void HandleOpenStyleEditor() => WordStructureManager.OpenStyleEditor(_wordApp!);
    protected override void HandleApplyStylePreset(StylePreset preset) => WordStructureManager.ApplyStylePreset(_wordApp!, preset);
    protected override void HandleCopyMoleculeInfo() => WordStructureManager.CopySelectedMoleculeInfo(_wordApp!);
    protected override void HandleCopySubstanceName() => WordStructureManager.CopySelectedSubstanceName(_wordApp!);
    protected override void HandleCopyFormula() => WordStructureManager.CopySelectedFormula(_wordApp!);
    protected override void HandleCopyMolecularWeight() => WordStructureManager.CopySelectedMolecularWeight(_wordApp!);
    protected override void HandleCopyInchiKey() => WordStructureManager.CopySelectedInchiKey(_wordApp!);
    protected override void HandleCopyAllSummary() => WordStructureManager.CopySelectedAllSummary(_wordApp!);
    protected override void HandleCopyMultiLine() => WordStructureManager.CopySelectedMultiLine(_wordApp!);
    protected override void HandleCopyTsvRow() => WordStructureManager.CopySelectedTsvRow(_wordApp!);
    protected override void HandleCopyMarkdown() => WordStructureManager.CopySelectedMarkdown(_wordApp!);
}
