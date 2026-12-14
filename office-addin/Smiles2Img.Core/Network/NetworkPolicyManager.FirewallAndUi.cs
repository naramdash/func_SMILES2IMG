using System;
using System.Threading;

namespace Smiles2Img.Network;

/// <summary>
/// WebView2 request firewall, blocked-lookup diagnostics/toasts, and shared Office Ribbon display strings.
/// </summary>
public static partial class NetworkPolicyManager
{
    /// <summary>
    /// Evaluates whether a WebView2 network request should be blocked by the active privacy policy.
    /// Ketcher (ketcher.local) is strictly local-only at all times; Mol* (molstar.local) allows
    /// external requests only when Online Lookup (for the active file) and Mol* Remote Fetch are enabled.
    /// </summary>
    public static bool ShouldBlockWebViewRequest(string virtualHostName, string? requestUri)
    {
        if (string.IsNullOrWhiteSpace(requestUri))
            return false;

        if (!Uri.TryCreate(requestUri, UriKind.Absolute, out var uri))
            return false;

        var scheme = uri.Scheme;
        if (string.Equals(scheme, "data", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(scheme, "blob", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(scheme, "about", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(scheme, "javascript", StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        if (string.Equals(scheme, "https", StringComparison.OrdinalIgnoreCase) &&
            !string.IsNullOrWhiteSpace(virtualHostName) &&
            string.Equals(uri.Host, virtualHostName, StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        // Ketcher is a 100% self-contained offline bundle; enforce defensive local whitelist unconditionally.
        if (string.Equals(virtualHostName, "ketcher.local", StringComparison.OrdinalIgnoreCase))
            return true;

        if (string.Equals(virtualHostName, "molstar.local", StringComparison.OrdinalIgnoreCase))
            return !CanUseMolstarRemoteFetch;

        return !IsOnlineEnabled;
    }

    /// <summary>
    /// Returns a concise user-facing explanation when an external PubChem/RCSB lookup is blocked.
    /// </summary>
    public static string GetPubChemBlockedMessage(string? query = null, string? documentKey = null)
    {
        var subject = string.IsNullOrWhiteSpace(query) ? "External lookup" : $"\"{query!.Trim()}\"";
        if (IsPolicyLocked)
            return $"{subject} blocked by administrator policy ({PolicyLockReason}).";
        if (!IsOnlineEnabledForDocument(documentKey))
            return $"{subject} blocked (Online Lookup is OFF for this file). Enable Online Lookup on the SMILES ribbon.";
        if (!AllowPubChemLookup)
            return $"{subject} blocked (PubChem Lookup disabled in About -> Network & Privacy).";
        return "";
    }

    /// <summary>
    /// Logs a blocked worksheet formula lookup to Diagnostics and emits at most one non-intrusive
    /// func_SMILES2IMG toast per cooldown window so bulk formula drags never spam popups.
    /// </summary>
    public static void NotifyFormulaLookupBlocked(string functionName, string query, string? documentKey = null)
    {
        var msg = GetPubChemBlockedMessage(query, documentKey);
        DiagnosticLog.Warn("OfflineMode", $"{functionName}: {msg}");

        if (SuppressToastForTest) return;

        long now = DateTime.UtcNow.Ticks;
        long prev = Volatile.Read(ref _lastBlockedToastUtcTicks);
        if (now - prev >= ToastCooldownTicks &&
            Interlocked.CompareExchange(ref _lastBlockedToastUtcTicks, now, prev) == prev)
        {
            string toastTitle = IsPolicyLocked ? "Offline Policy Active" : "Online Lookup: OFF";
            string toastBody = IsPolicyLocked
                ? $"Blocked by {PolicyLockReason}"
                : $"'{query}' skipped for this file. Enable Online Lookup on SMILES ribbon.";
            EmitWarningNotification(toastTitle, toastBody);
        }
    }

    // ================= Shared Ribbon Display Helpers (Excel / Word / PowerPoint) =================

    public static string GetRibbonLabel()
    {
        if (IsPolicyLocked) return "Online Lookup (Locked)";
        return IsOnlineEnabled ? "Online Lookup: ON" : "Online Lookup: OFF";
    }

    public static string GetRibbonScreentip()
    {
        if (IsPolicyLocked) return "Online Lookup Disabled (Administrator Policy)";
        return IsOnlineEnabled
            ? "Online Lookup: ON (Saved in This File)"
            : "Online Lookup: OFF (Offline Mode for This File)";
    }

    public static string GetRibbonSupertip()
    {
        if (IsPolicyLocked)
        {
            return $"External network access is locked OFF by {PolicyLockReason}.\n\n" +
                   "All 2D Indigo rendering, RDKit properties, Ketcher editing, built-in offline catalog, local 30-day cache, and local Mol* .pdb/.cif files remain 100% available offline.";
        }

        if (IsOnlineEnabled)
        {
            return "External network lookups are ENABLED for this file (PubChem Name/SMILES, RCSB PDB / AlphaFold 3D fetch, GitHub update check).\n\n" +
                   "Saved inside this document (CustomXMLParts) so the setting travels with the file. Click to turn OFF and block all external requests for proprietary structures.";
        }

        return "Offline Mode is active for this file (default for all new files). No chemical structures (SMILES) or requests are sent to external servers.\n\n" +
               "Click to enable Online Lookup for this document (saved in the file's CustomXMLParts). In Excel, #N/A name formulas in this workbook recalculate automatically when enabled.";
    }
}
