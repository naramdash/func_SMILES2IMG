using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;
using ExcelDna.Integration;
using ExcelDna.IntelliSense;
using ExcelDna.Logging;
using Smiles2Img.Network;
using Smiles2Img.Editors;
using Smiles2Img.UI;
using Smiles2Img.Office;
using Smiles2Img.Excel.Images;
using Smiles2Img.Excel.Editors;
using Smiles2Img.Excel.Ribbon;
using MSExcel = Microsoft.Office.Interop.Excel;

namespace Smiles2Img.Excel;

public sealed class AddIn : IExcelAddIn
{
    internal static volatile bool IsOpen;
    private static int _shutdownStarted;
    private static bool _intelliSenseInstalled;
    private static bool _policySubscribed;
    private static MSExcel.Application? _excelEvents;
    private static string? _savingWorkbookName;

    public void AutoOpen()
    {
        try
        {
            Interlocked.Exchange(ref _shutdownStarted, 0);
            IsOpen = true;
            DiagnosticLog.ExternalSink = msg => { try { LogDisplay.WriteLine(msg); } catch { } };
            NetworkPolicyManager.EnsureWatcherStarted();
            MoleculeNotification.AttachToNetworkPolicy();
            NetworkPolicyManager.RegisterActiveDocumentProvider(GetActiveWorkbookContext);
            if (!_policySubscribed)
            {
                _policySubscribed = true;
                NetworkPolicyManager.PolicyChanged += OnNetworkPolicyChanged;
            }
            ExcelAsyncUtil.QueueAsMacro(() =>
            {
                if (!IsOpen) return;
                try
                {
                    IntelliSenseServer.Install();
                    _intelliSenseInstalled = true;
                }
                catch (Exception error) { LogDisplay.WriteLine("IntelliSense install: " + error.Message); }
                if (!IsOpen)
                {
                    TryUninstallIntelliSense();
                    return;
                }
                try { FloatingPictures.Attach(); }
                catch (Exception error) { LogDisplay.WriteLine("SMILES2IMG.FLOAT events: " + error.Message); }
                try { ExcelStructureManager.Attach(); }
                catch (Exception error) { LogDisplay.WriteLine("Structure editor events: " + error.Message); }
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
        if (!IsOpen) return null;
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

    private static IEnumerable<MSExcel.Workbook> EnumerateUserWorkbooks(MSExcel.Application app)
    {
        var list = new List<MSExcel.Workbook>();
        try
        {
            foreach (MSExcel.Workbook wb in app.Workbooks)
            {
                try
                {
                    if (!IsAddinWorkbook(wb))
                        list.Add(wb);
                }
                catch { }
            }
        }
        catch { }
        return list;
    }

    internal static void SyncAllOpenWorkbooks(MSExcel.Application app, bool showOpenToastForSavedActive)
    {
        try
        {
            MSExcel.Workbook? activeWb = null;
            try
            {
                var candidate = app.ActiveWorkbook;
                if (candidate != null && !IsAddinWorkbook(candidate))
                    activeWb = candidate;
            }
            catch { }

            DocumentPolicySyncHelper.SyncAllOpen(
                EnumerateUserWorkbooks(app),
                activeWb,
                getKey: wb => wb.Name,
                getDisplayName: wb => wb.Name ?? "",
                hasDiskPath: wb => !string.IsNullOrWhiteSpace(wb.Path),
                showOpenToastForSavedActive: showOpenToastForSavedActive);
        }
        catch { }
    }

    private static void OnNewWorkbook(MSExcel.Workbook wb)
    {
        if (!IsOpen) return;
        try
        {
            if (wb == null || IsAddinWorkbook(wb)) return;
            var openKeys = _excelEvents != null ? CollectOpenWorkbookKeys(_excelEvents) : (IEnumerable<string>)Array.Empty<string>();
            var name = wb.Name;
            DocumentPolicySyncHelper.HandleNewDocument(openKeys, name, name);
        }
        catch { }
    }

    private static void OnWorkbookOpen(MSExcel.Workbook wb)
    {
        if (!IsOpen) return;
        try
        {
            if (wb == null || IsAddinWorkbook(wb)) return;
            var openKeys = _excelEvents != null ? CollectOpenWorkbookKeys(_excelEvents) : (IEnumerable<string>)Array.Empty<string>();
            var name = wb.Name;
            DocumentPolicySyncHelper.HandleOpenedDocument(openKeys, wb, name, name);
        }
        catch { }
    }

    private static void OnWorkbookActivate(MSExcel.Workbook wb)
    {
        if (!IsOpen) return;
        try
        {
            if (wb == null || IsAddinWorkbook(wb)) return;
            var openKeys = _excelEvents != null ? CollectOpenWorkbookKeys(_excelEvents) : (IEnumerable<string>)Array.Empty<string>();
            var name = wb.Name;
            DocumentPolicySyncHelper.HandleActivatedDocument(openKeys, wb, name, name);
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
            if (!IsOpen) return;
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
        if (!IsOpen) return;
        try
        {
            if (wb != null && !IsAddinWorkbook(wb))
                _savingWorkbookName = wb.Name;
        }
        catch { }
    }

    private static void OnWorkbookAfterSave(MSExcel.Workbook wb, bool success)
    {
        if (!IsOpen) return;
        try
        {
            if (success && wb != null && !IsAddinWorkbook(wb))
            {
                var newName = wb.Name;
                DocumentPolicySyncHelper.HandleSavedDocument(wb, _savingWorkbookName, newName, newName);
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
            if (!IsOpen) return;
            SmilesRibbon.InvalidateOnlineToggle();
            if (transitionedToOnline)
            {
                try
                {
                    var app = (MSExcel.Application)ExcelDnaUtil.Application;
                    int recalculated = ExcelStructureManager.RecalculateBlockedNameFormulas(app);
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

    private static void TryUninstallIntelliSense()
    {
        if (!_intelliSenseInstalled) return;
        _intelliSenseInstalled = false;
        try { IntelliSenseServer.Uninstall(); } catch { }
    }

    /// <summary>
    /// Idempotent teardown invoked from both <see cref="AutoClose"/> (manual XLL unload)
    /// and <see cref="SmilesRibbon.OnBeginShutdown"/> / <see cref="SmilesRibbon.OnDisconnection"/>
    /// (Excel host shutdown, where Excel-DNA does not invoke AutoClose).
    /// Must never schedule macros or perform heavy COM operations.
    /// </summary>
    internal static void Shutdown()
    {
        if (Interlocked.Exchange(ref _shutdownStarted, 1) != 0)
            return;

        // Immediately block any further QueueAsMacro scheduling or event callbacks.
        IsOpen = false;
        DiagnosticLog.ExternalSink = null;

        // 1. Unhook native Win32 hooks and detach Excel COM events first.
        try { ExcelStructureManager.Detach(); } catch { }
        try { FloatingPictures.Detach(); } catch { }
        try { FloatingPictureUpdates.ClearPending(); } catch { }
        try { DetachWorkbookPolicyEvents(); } catch { }
        if (_policySubscribed)
        {
            _policySubscribed = false;
            try { NetworkPolicyManager.PolicyChanged -= OnNetworkPolicyChanged; } catch { }
        }

        // 2. Uninstall IntelliSense WinEvent hooks, LdrDllNotification, and UIA monitor on Excel's main thread.
        TryUninstallIntelliSense();

        // 3. Tear down ribbon policy sync, shared runtime resources, and Excel session caches.
        try { SmilesRibbon.DetachPolicySync(); } catch { }
        OfficeRuntimeShutdown.CleanupCommon();
        try { CellImageUpdates.ClearPending(); } catch { }
        try { CellImages.ClearSessionCaches(); } catch { }
    }

    public void AutoClose()
    {
        Shutdown();
    }
}
