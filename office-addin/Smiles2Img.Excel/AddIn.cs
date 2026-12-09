using System;
using System.Collections.Generic;
using System.IO;
using ExcelDna.Integration;
using ExcelDna.IntelliSense;
using ExcelDna.Logging;
using Smiles2Img.Network;
using Smiles2Img.Editors;
using Smiles2Img.UI;
using Smiles2Img.Excel.Images;
using Smiles2Img.Excel.Editors;
using Smiles2Img.Excel.Ribbon;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel;

public sealed class AddIn : IExcelAddIn
{
    internal static volatile bool IsOpen;
    private static bool _policySubscribed;
    private static MSExcel.Application? _excelEvents;
    private static string? _savingWorkbookName;

    public void AutoOpen()
    {
        try
        {
            IsOpen = true;
            DiagnosticLog.ExternalSink = msg => { try { LogDisplay.WriteLine(msg); } catch { } };
            NetworkPolicyManager.EnsureWatcherStarted();
            NetworkPolicyManager.RegisterActiveDocumentProvider(GetActiveWorkbookContext);
            if (!_policySubscribed)
            {
                _policySubscribed = true;
                NetworkPolicyManager.PolicyChanged += OnNetworkPolicyChanged;
            }
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                try { IntelliSenseServer.Install(); }
                catch (Exception error) { LogDisplay.WriteLine("IntelliSense install: " + error.Message); }
                try { FloatingPictures.Attach(); }
                catch (Exception error) { LogDisplay.WriteLine("SMILES2IMG.FLOAT events: " + error.Message); }
                try { KetcherEditor.Attach(); }
                catch (Exception error) { LogDisplay.WriteLine("Ketcher events: " + error.Message); }
                try { AttachWorkbookPolicyEvents(); }
                catch (Exception error) { LogDisplay.WriteLine("Workbook policy events: " + error.Message); }
            });
        }
        catch (Exception error)
        {
            LogDisplay.WriteLine("SMILES2IMG startup: " + error.Message);
        }
    }

    internal static ActiveDocumentContext? GetActiveWorkbookContext()
    {
        try
        {
            var app = _excelEvents ?? (MSExcel.Application)ExcelDnaUtil.Application;
            var wb = app?.ActiveWorkbook;
            if (wb == null || IsAddinWorkbook(wb)) return null;
            var name = wb.Name;
            if (string.IsNullOrWhiteSpace(name)) return null;
            return new ActiveDocumentContext(name, name, wb);
        }
        catch
        {
            return null;
        }
    }

    private static bool IsAddinWorkbook(MSExcel.Workbook wb)
    {
        try { return wb.IsAddin; }
        catch { return false; }
    }

    private static List<string> CollectOpenWorkbookKeys(MSExcel.Application app)
    {
        var keys = new List<string>();
        try
        {
            foreach (MSExcel.Workbook wb in app.Workbooks)
            {
                try
                {
                    if (IsAddinWorkbook(wb)) continue;
                    if (!string.IsNullOrWhiteSpace(wb.Name))
                        keys.Add(wb.Name);
                }
                catch { }
            }
        }
        catch { }
        return keys;
    }

    private static void AttachWorkbookPolicyEvents()
    {
        var app = (MSExcel.Application)ExcelDnaUtil.Application;
        if (_excelEvents != null) DetachWorkbookPolicyEvents();

        _excelEvents = app;
        var appEvents = (MSExcel.AppEvents_Event)app;
        appEvents.NewWorkbook += OnNewWorkbook;
        appEvents.WorkbookOpen += OnWorkbookOpen;
        appEvents.WorkbookActivate += OnWorkbookActivate;
        appEvents.WindowActivate += OnWindowActivate;
        appEvents.WorkbookDeactivate += OnWorkbookDeactivate;
        appEvents.WorkbookBeforeSave += OnWorkbookBeforeSave;
        appEvents.WorkbookAfterSave += OnWorkbookAfterSave;

        SyncAllOpenWorkbooks(app, showOpenToastForSavedActive: true);
    }

    private static void DetachWorkbookPolicyEvents()
    {
        if (_excelEvents == null) return;
        var appEvents = (MSExcel.AppEvents_Event)_excelEvents;
        try { appEvents.NewWorkbook -= OnNewWorkbook; } catch { }
        try { appEvents.WorkbookOpen -= OnWorkbookOpen; } catch { }
        try { appEvents.WorkbookActivate -= OnWorkbookActivate; } catch { }
        try { appEvents.WindowActivate -= OnWindowActivate; } catch { }
        try { appEvents.WorkbookDeactivate -= OnWorkbookDeactivate; } catch { }
        try { appEvents.WorkbookBeforeSave -= OnWorkbookBeforeSave; } catch { }
        try { appEvents.WorkbookAfterSave -= OnWorkbookAfterSave; } catch { }
        _excelEvents = null;
        _savingWorkbookName = null;
    }

    internal static void SyncAllOpenWorkbooks(MSExcel.Application app, bool showOpenToastForSavedActive)
    {
        try
        {
            var openKeys = new List<string>();
            MSExcel.Workbook? activeWb = null;
            try { activeWb = app.ActiveWorkbook; } catch { }
            string? activeName = null;
            try { if (activeWb != null && !IsAddinWorkbook(activeWb)) activeName = activeWb.Name; } catch { }

            foreach (MSExcel.Workbook wb in app.Workbooks)
            {
                try
                {
                    if (IsAddinWorkbook(wb)) continue;
                    var name = wb.Name;
                    if (string.IsNullOrWhiteSpace(name)) continue;
                    openKeys.Add(name);

                    if (!string.Equals(name, activeName, StringComparison.OrdinalIgnoreCase))
                    {
                        var saved = NetworkPolicyManager.LoadFromCustomXmlParts(wb);
                        NetworkPolicyManager.RegisterDocumentState(name, saved ?? false);
                    }
                }
                catch { }
            }

            NetworkPolicyManager.PruneClosedDocuments(openKeys);

            if (activeWb != null && !string.IsNullOrWhiteSpace(activeName))
            {
                var saved = NetworkPolicyManager.LoadFromCustomXmlParts(activeWb);
                bool hasDiskPath = false;
                try { hasDiskPath = !string.IsNullOrWhiteSpace(activeWb.Path); } catch { }
                NetworkPolicyManager.ActivateDocument(
                    activeName!,
                    activeName!,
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

    private static void OnNewWorkbook(MSExcel.Workbook wb)
    {
        try
        {
            if (wb == null || IsAddinWorkbook(wb)) return;
            if (_excelEvents != null)
                NetworkPolicyManager.PruneClosedDocuments(CollectOpenWorkbookKeys(_excelEvents));

            var name = wb.Name;
            NetworkPolicyManager.ActivateDocument(
                name,
                name,
                storedOnlineState: false,
                forceReplaceState: true,
                showOpenToastIfOnline: false);
        }
        catch { }
    }

    private static void OnWorkbookOpen(MSExcel.Workbook wb)
    {
        try
        {
            if (wb == null || IsAddinWorkbook(wb)) return;
            if (_excelEvents != null)
                NetworkPolicyManager.PruneClosedDocuments(CollectOpenWorkbookKeys(_excelEvents));

            var name = wb.Name;
            var saved = NetworkPolicyManager.LoadFromCustomXmlParts(wb);
            NetworkPolicyManager.ActivateDocument(
                name,
                name,
                storedOnlineState: saved ?? false,
                forceReplaceState: true,
                showOpenToastIfOnline: saved == true);
        }
        catch { }
    }

    private static void OnWorkbookActivate(MSExcel.Workbook wb)
    {
        try
        {
            if (wb == null || IsAddinWorkbook(wb)) return;
            if (_excelEvents != null)
                NetworkPolicyManager.PruneClosedDocuments(CollectOpenWorkbookKeys(_excelEvents));

            var name = wb.Name;
            var saved = NetworkPolicyManager.LoadFromCustomXmlParts(wb);
            NetworkPolicyManager.ActivateDocument(
                name,
                name,
                storedOnlineState: saved,
                forceReplaceState: false,
                showOpenToastIfOnline: false);
        }
        catch { }
    }

    private static void OnWindowActivate(MSExcel.Workbook wb, MSExcel.Window wn)
        => OnWorkbookActivate(wb);

    private static void OnWorkbookDeactivate(MSExcel.Workbook wb)
    {
        if (!IsOpen) return;
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            try
            {
                var app = _excelEvents ?? (MSExcel.Application)ExcelDnaUtil.Application;
                if (app != null)
                    SyncAllOpenWorkbooks(app, showOpenToastForSavedActive: false);
            }
            catch { }
        });
    }

    private static void OnWorkbookBeforeSave(MSExcel.Workbook wb, bool saveAsUi, ref bool cancel)
    {
        try
        {
            if (wb != null && !IsAddinWorkbook(wb))
                _savingWorkbookName = wb.Name;
        }
        catch { }
    }

    private static void OnWorkbookAfterSave(MSExcel.Workbook wb, bool success)
    {
        try
        {
            if (success && wb != null && !IsAddinWorkbook(wb))
            {
                var newName = wb.Name;
                if (!string.IsNullOrWhiteSpace(_savingWorkbookName) &&
                    !string.Equals(_savingWorkbookName, newName, StringComparison.OrdinalIgnoreCase))
                {
                    NetworkPolicyManager.RenameDocumentState(_savingWorkbookName, newName, newName);
                }

                var saved = NetworkPolicyManager.LoadFromCustomXmlParts(wb);
                NetworkPolicyManager.ActivateDocument(
                    newName,
                    newName,
                    storedOnlineState: saved,
                    forceReplaceState: false,
                    showOpenToastIfOnline: false);
            }
        }
        catch { }
        finally
        {
            _savingWorkbookName = null;
        }
    }

    private static void OnNetworkPolicyChanged(bool isOnlineNow, bool transitionedToOnline)
    {
        if (!IsOpen) return;
        ExcelAsyncUtil.QueueAsMacro(() =>
        {
            SmilesRibbon.InvalidateOnlineToggle();
            if (transitionedToOnline)
            {
                try
                {
                    var app = (MSExcel.Application)ExcelDnaUtil.Application;
                    int recalculated = KetcherEditor.RecalculateBlockedNameFormulas(app);
                    if (recalculated > 0)
                    {
                        MoleculeNotification.NotifyInfo(
                            "Online Lookup: ON",
                            $"Recalculating {recalculated} #N/A name formula cell(s)");
                    }
                }
                catch (Exception ex)
                {
                    DiagnosticLog.Warn("AddIn", "Auto-recalc on Online Lookup ON failed: " + ex.Message);
                }
            }
        });
    }

    public void AutoClose()
    {
        DiagnosticLog.ExternalSink = null;
        NetworkPolicyManager.RegisterActiveDocumentProvider(null);
        if (_policySubscribed)
        {
            _policySubscribed = false;
            NetworkPolicyManager.PolicyChanged -= OnNetworkPolicyChanged;
        }
        try { DetachWorkbookPolicyEvents(); } catch { }
        try { SmilesRibbon.DetachPolicySync(); } catch { }
        try { PooledWebView2DialogForm.DisposeAllPooled(); } catch { }
        try { PubChemResolver.FlushDirtyCaches(); } catch { }
        try { CellImageUpdates.ClearPending(); } catch { }
        try { CellImages.ClearSessionCaches(); } catch { }
        try { KetcherEditor.Detach(); } catch { }
        try { FloatingPictures.Detach(); } catch { }
        try { IntelliSenseServer.Uninstall(); } catch { }
        IsOpen = false;
    }
}
