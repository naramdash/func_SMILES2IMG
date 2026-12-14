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
    private readonly RibbonPolicyBridge _ribbonPolicy = new();
    private int _runtimeCleanedUp;

    public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
    {
        try
        {
            System.Threading.Interlocked.Exchange(ref _runtimeCleanedUp, 0);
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
            wordEvents.NewDocument += OnNewDocument;
            wordEvents.DocumentOpen += OnDocumentOpen;
            wordEvents.DocumentChange += OnDocumentChange;
            wordEvents.WindowActivate += OnWindowActivate;
            MoleculeNotification.AttachToNetworkPolicy();
            NetworkPolicyManager.RegisterActiveDocumentProvider(GetActiveDocumentContext);
            mouseHook = new ThreadMouseDoubleClickHook(() =>
                wordApp != null ? WordStructureManager.TryPrepareFloatingDoubleClickAction(wordApp) : null, "_WwG");
            SyncAllOpenDocuments(showOpenToastForSavedActive: true);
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

            if (wordEvents != null)
            {
                try { wordEvents.WindowBeforeDoubleClick -= WordStructureManager.OnWindowBeforeDoubleClick; } catch { }
                try { wordEvents.NewDocument -= OnNewDocument; } catch { }
                try { wordEvents.DocumentOpen -= OnDocumentOpen; } catch { }
                try { wordEvents.DocumentChange -= OnDocumentChange; } catch { }
                try { wordEvents.WindowActivate -= OnWindowActivate; } catch { }
                wordEvents = null;
            }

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
            if (wordApp != null)
            {
                try { if (Marshal.IsComObject(wordApp)) Marshal.ReleaseComObject(wordApp); } catch { }
                wordApp = null;
            }
        }
        catch { }
    }

    public void OnAddInsUpdate(ref Array custom) { }
    public void OnStartupComplete(ref Array custom) => SyncAllOpenDocuments(showOpenToastForSavedActive: true);
    public void OnBeginShutdown(ref Array custom) => CleanupRuntimeResources();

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

    private ActiveDocumentContext? GetActiveDocumentContext()
    {
        try
        {
            if (wordApp == null || wordApp.Documents.Count == 0) return null;
            var doc = wordApp.ActiveDocument;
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
            if (wordApp == null) return keys;
            foreach (MSWord.Document doc in wordApp.Documents)
            {
                var key = GetDocumentKey(doc);
                if (!string.IsNullOrWhiteSpace(key))
                    keys.Add(key);
            }
        }
        catch { }
        return keys;
    }

    private void SyncAllOpenDocuments(bool showOpenToastForSavedActive)
    {
        try
        {
            if (wordApp == null) return;
            var openDocs = new List<MSWord.Document>();
            foreach (MSWord.Document doc in wordApp.Documents)
                openDocs.Add(doc);

            MSWord.Document? activeDoc = null;
            try { if (wordApp.Documents.Count > 0) activeDoc = wordApp.ActiveDocument; } catch { }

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
            if (wordApp == null) return;
            var openKeys = CollectOpenDocumentKeys();
            if (wordApp.Documents.Count == 0)
            {
                NetworkPolicyManager.PruneClosedDocuments(openKeys);
                NetworkPolicyManager.SetNoActiveDocument();
                return;
            }
            var doc = wordApp.ActiveDocument;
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

    private void OnWindowActivate(MSWord.Document doc, MSWord.Window wn)
    {
        try
        {
            if (doc == null) return;
            DocumentPolicySyncHelper.HandleActivatedDocument(CollectOpenDocumentKeys(), doc, GetDocumentKey(doc), GetDocumentDisplayName(doc));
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

    public void OnRibbonLoad(IRibbonUI ribbonUI)
    {
        _ribbonPolicy.Attach(ribbonUI);
        SyncAllOpenDocuments(showOpenToastForSavedActive: true);
    }

    public bool GetOnlineLookupPressed(IRibbonControl control) => NetworkPolicyManager.IsOnlineEnabled;
    public bool GetOnlineLookupEnabled(IRibbonControl control) => !NetworkPolicyManager.IsPolicyLocked;
    public string GetOnlineLookupLabel(IRibbonControl control) => NetworkPolicyManager.GetRibbonLabel();
    public string GetOnlineLookupScreentip(IRibbonControl control) => NetworkPolicyManager.GetRibbonScreentip();
    public string GetOnlineLookupSupertip(IRibbonControl control) => NetworkPolicyManager.GetRibbonSupertip();

    public void OnToggleOnlineLookup(IRibbonControl control, bool pressed)
        => _ribbonPolicy.HandleToggle(pressed, "document", "WordAddIn");

    private void RunSafe(Action<MSWord.Application> action)
    {
        if (wordApp == null) return;
        try { action(wordApp); }
        catch (Exception ex) { DiagnosticLog.Error("WordAddIn", "Ribbon error: " + ex.Message); }
    }

    public void OnInsertMolecule(IRibbonControl control) => RunSafe(WordStructureManager.InsertMolecule);
    public void OnInsertMolstar(IRibbonControl control) => RunSafe(WordStructureManager.InsertMolstarStructure);
    public void OnPasteStructure(IRibbonControl control) => RunSafe(WordStructureManager.PasteStructureFromSelectionOrClipboard);
    public void OnCopySmiles(IRibbonControl control) => RunSafe(WordStructureManager.CopySelectedMoleculeSmiles);
    public void OnCopyInchi(IRibbonControl control) => RunSafe(WordStructureManager.CopySelectedMoleculeInchi);
    public void OnCopyCdxml(IRibbonControl control) => RunSafe(WordStructureManager.CopySelectedMoleculeCdxml);
    public void OnCopyKet(IRibbonControl control) => RunSafe(WordStructureManager.CopySelectedMoleculeKet);
    public void OnCopySvg(IRibbonControl control) => RunSafe(WordStructureManager.CopySelectedMoleculeSvg);

    public void OnOpenStyleEditor(IRibbonControl control) => RunSafe(WordStructureManager.OpenStyleEditor);
    public object? GetStylePresetImage(IRibbonControl control) => RibbonPictureHelper.GetStylePresetPicture(control?.Tag, control?.Id);
    public object? GetStructureRibbonImage(IRibbonControl control) => RibbonPictureHelper.GetStructureRibbonPicture(control?.Tag, control?.Id);
    public void OnStylePresetStandard(IRibbonControl control) => RunSafe(a => WordStructureManager.ApplyStylePreset(a, StylePresets.StandardColor));
    public void OnStylePresetAcs(IRibbonControl control) => RunSafe(a => WordStructureManager.ApplyStylePreset(a, StylePresets.Acs));
    public void OnStylePresetAcsColor(IRibbonControl control) => RunSafe(a => WordStructureManager.ApplyStylePreset(a, StylePresets.AcsColor));
    public void OnStylePresetPatent(IRibbonControl control) => RunSafe(a => WordStructureManager.ApplyStylePreset(a, StylePresets.Patent));
    public void OnStylePresetTextbook(IRibbonControl control) => RunSafe(a => WordStructureManager.ApplyStylePreset(a, StylePresets.Textbook));
    public void OnStylePresetExpanded(IRibbonControl control) => RunSafe(a => WordStructureManager.ApplyStylePreset(a, StylePresets.Expanded));
    public void OnStylePresetSlide(IRibbonControl control) => RunSafe(a => WordStructureManager.ApplyStylePreset(a, StylePresets.Slide));
    public void OnStylePresetDarkMono(IRibbonControl control) => RunSafe(a => WordStructureManager.ApplyStylePreset(a, StylePresets.DarkMono));
    public void OnStylePresetDark(IRibbonControl control) => RunSafe(a => WordStructureManager.ApplyStylePreset(a, StylePresets.Dark));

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
