using System;
using System.Reflection;
using System.Windows.Forms;
using Smiles2Img.Network;
using Smiles2Img.Office.Com;
using Smiles2Img.UI;

namespace Smiles2Img.Office;

/// <summary>
/// Shared Ribbon Online Lookup toggle workflow and UI-thread invalidation helpers
/// reused across Excel, Word, and PowerPoint add-ins without COM inheritance coupling.
/// </summary>
public static class RibbonOnlineLookupHelper
{
    public static void HandleToggle(bool pressed, Action invalidateToggle, string documentNoun, string logTag)
    {
        try
        {
            if (NetworkPolicyManager.IsPolicyLocked)
            {
                try { invalidateToggle(); } catch { }
                MoleculeNotification.NotifyWarning("Online Lookup Locked", NetworkPolicyManager.PolicyLockReason);
                return;
            }

            NetworkPolicyManager.SetOnlineLookupEnabled(pressed, out bool persistedToFile);
            try { invalidateToggle(); } catch { }

            if (pressed)
            {
                MoleculeNotification.NotifyInfo(
                    "Online Lookup: ON",
                    persistedToFile
                        ? $"Saved in this {documentNoun} — PubChem & Mol* lookups enabled"
                        : "Enabled for this session — PubChem & Mol* lookups active");
            }
            else
            {
                MoleculeNotification.NotifyWarning(
                    "Online Lookup: OFF",
                    $"Offline Mode active for this {documentNoun} (external lookups blocked)");
            }
        }
        catch (Exception ex)
        {
            DiagnosticLog.Error(logTag, "Online Lookup toggle error: " + ex.Message);
        }
    }

    public static bool TryInvokeRibbonAction(object target, string actionName, params object?[] args)
    {
        var method = target.GetType().GetMethod(actionName, BindingFlags.Public | BindingFlags.Instance);
        if (method == null) return false;
        method.Invoke(target, args);
        return true;
    }
}

/// <summary>
/// Manages COM add-in <see cref="IRibbonUI"/> reference, WinForms UI-thread marshaling handle,
/// and <see cref="NetworkPolicyManager.PolicyChanged"/> subscription lifecycle for Word and PowerPoint.
/// </summary>
public sealed class RibbonPolicyBridge : IDisposable
{
    private volatile IRibbonUI? _ribbon;
    private volatile Control? _uiMarshalControl;
    private bool _policySubscribed;

    public void Attach(IRibbonUI ribbonUI)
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

    public void InvalidateOnlineToggle()
    {
        try { _ribbon?.InvalidateControl(RibbonXmlBuilder.OnlineLookupToggleId); } catch { }
    }

    public void HandleToggle(bool pressed, string documentNoun, string logTag)
        => RibbonOnlineLookupHelper.HandleToggle(pressed, InvalidateOnlineToggle, documentNoun, logTag);

    private void OnNetworkPolicyChanged(bool isOnlineNow, bool transitionedToOnline)
    {
        var marshal = _uiMarshalControl;
        if (marshal != null && !marshal.IsDisposed && marshal.IsHandleCreated)
        {
            if (marshal.InvokeRequired)
            {
                try { marshal.BeginInvoke((Action)InvalidateOnlineToggle); } catch { }
                return;
            }
            InvalidateOnlineToggle();
            return;
        }

        // Never invoke Office COM IRibbonUI directly from a background MTA thread.
        if (System.Threading.Thread.CurrentThread.GetApartmentState() == System.Threading.ApartmentState.STA)
            InvalidateOnlineToggle();
    }

    public void Dispose()
    {
        if (_policySubscribed)
        {
            _policySubscribed = false;
            NetworkPolicyManager.PolicyChanged -= OnNetworkPolicyChanged;
        }
        try { _uiMarshalControl?.Dispose(); } catch { }
        _uiMarshalControl = null;
        _ribbon = null;
    }
}
