using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Threading;
using Smiles2Img.Network;
using Smiles2Img.Rendering;
using Smiles2Img.UI;

namespace Smiles2Img.Office.Com;

/// <summary>
/// Non-generic COM-visible base class unifying IDTExtensibility2 lifecycle, Ribbon XML dispatch,
/// Online Lookup policy synchronization, double-click hook teardown, and all shared Ribbon callbacks
/// across Word and PowerPoint COM Add-ins (preserving AutoDual COM visibility).
/// </summary>
[ComVisible(true)]
public abstract class OfficeComAddInBase : IDTExtensibility2, IRibbonExtensibility
{
    private object? _hostApplication;
    private object? _addInInst;
    private ThreadMouseDoubleClickHook? _mouseHook;
    private readonly RibbonPolicyBridge _ribbonPolicy = new();
    private int _runtimeCleanedUp;

    protected object? HostApplication => _hostApplication;

    protected abstract string HostDisplayName { get; }
    protected abstract string DocumentNoun { get; }
    protected abstract string LogTag { get; }
    protected abstract Assembly AddInAssembly { get; }

    protected abstract void OnHostConnected(object application);
    protected abstract void DetachHostEvents();
    protected abstract ThreadMouseDoubleClickHook? CreateDoubleClickHook();
    protected abstract ActiveDocumentContext? GetActiveDocumentContext();
    protected abstract void SyncAllOpenDocuments(bool showOpenToastForSavedActive);
    protected abstract IntPtr GetHostWindowHandle();

    protected abstract void HandleInsertMolecule();
    protected abstract void HandleInsertMolstar();
    protected abstract void HandlePasteStructure();
    protected abstract void HandleCopySmiles();
    protected abstract void HandleCopyInchi();
    protected abstract void HandleCopyCdxml();
    protected abstract void HandleCopyKet();
    protected abstract void HandleCopySvg();
    protected abstract void HandleCopyCas();
    protected abstract void HandleCopyImage();
    protected abstract void HandleOpenStyleEditor();
    protected abstract void HandleApplyStylePreset(StylePreset preset);
    protected abstract void HandleCopyMoleculeInfo();
    protected abstract void HandleCopySubstanceName();
    protected abstract void HandleCopyFormula();
    protected abstract void HandleCopyMolecularWeight();
    protected abstract void HandleCopyInchiKey();
    protected abstract void HandleCopyAllSummary();
    protected abstract void HandleCopyMultiLine();
    protected abstract void HandleCopyTsvRow();
    protected abstract void HandleCopyMarkdown();

    public abstract string GetCustomUI(string RibbonID);

    public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
    {
        try
        {
            Interlocked.Exchange(ref _runtimeCleanedUp, 0);
            _hostApplication = Application;
            _addInInst = AddInInst;
            try
            {
                if (AddInInst != null)
                    ((dynamic)AddInInst).Object = this;
            }
            catch { }

            var asmDir = Path.GetDirectoryName(AddInAssembly.Location) ?? "";
            NativeIndigo.Initialize(asmDir);

            OnHostConnected(Application);
            MoleculeNotification.AttachToNetworkPolicy();
            NetworkPolicyManager.RegisterActiveDocumentProvider(GetActiveDocumentContext);
            _mouseHook = CreateDoubleClickHook();
            SyncAllOpenDocuments(showOpenToastForSavedActive: true);
        }
        catch (Exception ex)
        {
            DialogHelper.ShowWarning("Failed to initialize func_SMILES2IMG:\n" + ex.Message);
        }
    }

    private void CleanupRuntimeResources()
    {
        if (Interlocked.Exchange(ref _runtimeCleanedUp, 1) != 0)
            return;

        try
        {
            try { _mouseHook?.Dispose(); } catch { }
            _mouseHook = null;

            try { DetachHostEvents(); } catch { }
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

            if (_addInInst != null)
            {
                try { ((dynamic)_addInInst).Object = null; } catch { }
                try { if (Marshal.IsComObject(_addInInst)) Marshal.ReleaseComObject(_addInInst); } catch { }
                _addInInst = null;
            }
            if (_hostApplication != null)
            {
                try { if (Marshal.IsComObject(_hostApplication)) Marshal.ReleaseComObject(_hostApplication); } catch { }
                _hostApplication = null;
            }
        }
        catch { }
    }

    public void OnAddInsUpdate(ref Array custom) { }
    public void OnStartupComplete(ref Array custom) => SyncAllOpenDocuments(showOpenToastForSavedActive: true);
    public void OnBeginShutdown(ref Array custom) => CleanupRuntimeResources();

    public bool ExecuteRibbonAction(string actionName)
        => RibbonOnlineLookupHelper.TryInvokeRibbonAction(this, actionName, new object?[] { null });

    public bool ExecuteRibbonToggleAction(string actionName, bool pressed)
        => RibbonOnlineLookupHelper.TryInvokeRibbonAction(this, actionName, null, pressed);

    public bool IsOnlineLookupEnabled() => NetworkPolicyManager.IsOnlineEnabled;
    public string GetOnlineLookupRibbonLabel() => NetworkPolicyManager.GetRibbonLabel();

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
        => _ribbonPolicy.HandleToggle(pressed, DocumentNoun, LogTag);

    protected void RunSafe(Action action)
    {
        if (_hostApplication == null) return;
        try { action(); }
        catch (Exception ex) { DiagnosticLog.Error(LogTag, "Ribbon error: " + ex.Message); }
    }

    public void OnInsertMolecule(IRibbonControl control) => RunSafe(HandleInsertMolecule);
    public void OnInsertMolstar(IRibbonControl control) => RunSafe(HandleInsertMolstar);
    public void OnPasteStructure(IRibbonControl control) => RunSafe(HandlePasteStructure);
    public void OnCopySmiles(IRibbonControl control) => RunSafe(HandleCopySmiles);
    public void OnCopyInchi(IRibbonControl control) => RunSafe(HandleCopyInchi);
    public void OnCopyCdxml(IRibbonControl control) => RunSafe(HandleCopyCdxml);
    public void OnCopyKet(IRibbonControl control) => RunSafe(HandleCopyKet);
    public void OnCopySvg(IRibbonControl control) => RunSafe(HandleCopySvg);
    public void OnCopyCas(IRibbonControl control) => RunSafe(HandleCopyCas);
    public void OnCopyImage(IRibbonControl control) => RunSafe(HandleCopyImage);

    public void OnOpenStyleEditor(IRibbonControl control) => RunSafe(HandleOpenStyleEditor);
    public object? GetStylePresetImage(IRibbonControl control) => RibbonPictureHelper.GetStylePresetPicture(control?.Tag, control?.Id);
    public object? GetStructureRibbonImage(IRibbonControl control) => RibbonPictureHelper.GetStructureRibbonPicture(control?.Tag, control?.Id);

    public void OnStylePresetStandard(IRibbonControl control) => RunSafe(() => HandleApplyStylePreset(StylePresets.StandardColor));
    public void OnStylePresetAcs(IRibbonControl control) => RunSafe(() => HandleApplyStylePreset(StylePresets.Acs));
    public void OnStylePresetAcsColor(IRibbonControl control) => RunSafe(() => HandleApplyStylePreset(StylePresets.AcsColor));
    public void OnStylePresetPatent(IRibbonControl control) => RunSafe(() => HandleApplyStylePreset(StylePresets.Patent));
    public void OnStylePresetTextbook(IRibbonControl control) => RunSafe(() => HandleApplyStylePreset(StylePresets.Textbook));
    public void OnStylePresetExpanded(IRibbonControl control) => RunSafe(() => HandleApplyStylePreset(StylePresets.Expanded));
    public void OnStylePresetSlide(IRibbonControl control) => RunSafe(() => HandleApplyStylePreset(StylePresets.Slide));
    public void OnStylePresetDarkMono(IRibbonControl control) => RunSafe(() => HandleApplyStylePreset(StylePresets.DarkMono));
    public void OnStylePresetDark(IRibbonControl control) => RunSafe(() => HandleApplyStylePreset(StylePresets.Dark));

    public void OnCopyMoleculeInfo(IRibbonControl control) => RunSafe(HandleCopyMoleculeInfo);
    public void OnCopySubstanceName(IRibbonControl control) => RunSafe(HandleCopySubstanceName);
    public void OnCopyFormula(IRibbonControl control) => RunSafe(HandleCopyFormula);
    public void OnCopyMolecularWeight(IRibbonControl control) => RunSafe(HandleCopyMolecularWeight);
    public void OnCopyInchiKey(IRibbonControl control) => RunSafe(HandleCopyInchiKey);
    public void OnCopyAllSummary(IRibbonControl control) => RunSafe(HandleCopyAllSummary);
    public void OnCopyMultiLine(IRibbonControl control) => RunSafe(HandleCopyMultiLine);
    public void OnCopyTsvRow(IRibbonControl control) => RunSafe(HandleCopyTsvRow);
    public void OnCopyMarkdown(IRibbonControl control) => RunSafe(HandleCopyMarkdown);

    public void OnOpenDocs(IRibbonControl control)
        => DialogHelper.OpenUrl(AboutDialog.GetDocsUrl(HostDisplayName));

    public void OnAbout(IRibbonControl control)
        => DialogHelper.ShowAbout(GetHostWindowHandle(), HostDisplayName);
}
