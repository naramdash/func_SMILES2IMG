using System;
using System.Collections.Generic;
using Smiles2Img.Editors;
using Smiles2Img.Network;
using Smiles2Img.UI;

namespace Smiles2Img.Office;

/// <summary>
/// Common teardown sequence shared by Excel, Word, and PowerPoint add-ins so every host
/// releases background UI loops, watchers, WebView2 pools, and dirty caches consistently.
/// </summary>
public static class OfficeRuntimeShutdown
{
    public static void CleanupCommon()
    {
        try { MoleculeNotification.DetachFromNetworkPolicy(); } catch { }
        try { FloatingToast.Shutdown(); } catch { }
        try { NetworkPolicyManager.RegisterActiveDocumentProvider(null); } catch { }
        try { NetworkPolicyManager.StopWatcher(); } catch { }
        try { PooledWebView2DialogForm.DisposeAllPooled(); } catch { }
        try { PubChemResolver.FlushDirtyCaches(); } catch { }
        try { UiIcons.DisposeCachedResources(); } catch { }
        try { UiTheme.DisposeCachedFonts(); } catch { }
        try { Smiles2Img.Rendering.MoleculeRenderer.DisposeTrackedSessions(); } catch { }
    }
}

/// <summary>
/// Shared per-document Online Lookup policy synchronization helpers reused by Excel, Word,
/// and PowerPoint add-in lifecycle handlers without hiding host-specific COM event quirks.
/// </summary>
public static class DocumentPolicySyncHelper
{
    public static void SyncAllOpen<TDoc>(
        IEnumerable<TDoc> openDocs,
        TDoc? activeDoc,
        Func<TDoc, string?> getKey,
        Func<TDoc, string> getDisplayName,
        Func<TDoc, bool> hasDiskPath,
        bool showOpenToastForSavedActive)
        where TDoc : class
    {
        var openKeys = new List<string>();
        string? activeKey = activeDoc != null ? getKey(activeDoc) : null;

        foreach (var doc in openDocs)
        {
            try
            {
                var key = getKey(doc);
                if (string.IsNullOrWhiteSpace(key)) continue;
                openKeys.Add(key!);

                if (!string.Equals(key, activeKey, StringComparison.OrdinalIgnoreCase))
                {
                    var saved = NetworkPolicyManager.LoadFromCustomXmlParts(doc);
                    NetworkPolicyManager.RegisterDocumentState(key!, saved ?? false);
                }
            }
            catch { }
        }

        NetworkPolicyManager.PruneClosedDocuments(openKeys);

        if (activeDoc != null && !string.IsNullOrWhiteSpace(activeKey))
        {
            var saved = NetworkPolicyManager.LoadFromCustomXmlParts(activeDoc);
            bool onDisk = false;
            try { onDisk = hasDiskPath(activeDoc); } catch { }
            NetworkPolicyManager.ActivateDocument(
                activeKey!,
                getDisplayName(activeDoc),
                storedOnlineState: saved ?? false,
                forceReplaceState: false,
                showOpenToastIfOnline: showOpenToastForSavedActive && onDisk && saved == true);
        }
        else
        {
            NetworkPolicyManager.SetNoActiveDocument();
        }
    }

    public static void HandleNewDocument(IEnumerable<string> openKeys, string key, string displayName)
    {
        NetworkPolicyManager.PruneClosedDocuments(openKeys);
        NetworkPolicyManager.ActivateDocument(
            key,
            displayName,
            storedOnlineState: false,
            forceReplaceState: true,
            showOpenToastIfOnline: false);
    }

    public static void HandleOpenedDocument(IEnumerable<string> openKeys, object doc, string key, string displayName)
    {
        NetworkPolicyManager.PruneClosedDocuments(openKeys);
        var saved = NetworkPolicyManager.LoadFromCustomXmlParts(doc);
        NetworkPolicyManager.ActivateDocument(
            key,
            displayName,
            storedOnlineState: saved ?? false,
            forceReplaceState: true,
            showOpenToastIfOnline: saved == true);
    }

    public static void HandleActivatedDocument(IEnumerable<string> openKeys, object doc, string key, string displayName)
    {
        NetworkPolicyManager.PruneClosedDocuments(openKeys);
        var saved = NetworkPolicyManager.LoadFromCustomXmlParts(doc);
        NetworkPolicyManager.ActivateDocument(
            key,
            displayName,
            storedOnlineState: saved,
            forceReplaceState: false,
            showOpenToastIfOnline: false);
    }

    public static void HandleSavedDocument(object doc, string? previousKey, string newKey, string newDisplayName)
    {
        if (!string.IsNullOrWhiteSpace(previousKey) &&
            !string.Equals(previousKey, newKey, StringComparison.OrdinalIgnoreCase))
        {
            NetworkPolicyManager.RenameDocumentState(previousKey!, newKey, newDisplayName);
        }

        var saved = NetworkPolicyManager.LoadFromCustomXmlParts(doc);
        NetworkPolicyManager.ActivateDocument(
            newKey,
            newDisplayName,
            storedOnlineState: saved,
            forceReplaceState: false,
            showOpenToastIfOnline: false);
    }
}
