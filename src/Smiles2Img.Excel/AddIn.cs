using System;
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

    public void AutoOpen()
    {
        try
        {
            IsOpen = true;
            DiagnosticLog.ExternalSink = msg => { try { LogDisplay.WriteLine(msg); } catch { } };
            NetworkPolicyManager.EnsureWatcherStarted();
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
            });
        }
        catch (Exception error)
        {
            LogDisplay.WriteLine("SMILES2IMG startup: " + error.Message);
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
                        MoleculeNotification.NotifyCopied(
                            "Online Lookup ON",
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
        if (_policySubscribed)
        {
            _policySubscribed = false;
            NetworkPolicyManager.PolicyChanged -= OnNetworkPolicyChanged;
        }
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
