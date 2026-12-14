using System;
using System.Collections.Generic;
using System.Threading;

namespace Smiles2Img.Network;

/// <summary>
/// Per-document Online Lookup lifecycle tracking across open Excel Workbooks, Word Documents,
/// and PowerPoint Presentations.
/// </summary>
public static partial class NetworkPolicyManager
{
    /// <summary>
    /// Registers a non-active open document's policy state in memory (for background Excel workbook isolation).
    /// </summary>
    public static void RegisterDocumentState(string documentKey, bool onlineEnabled, bool suppressOpenToast = false)
    {
        if (string.IsNullOrWhiteSpace(documentKey)) return;
        var key = documentKey.Trim();
        DocumentOnlineStates[key] = onlineEnabled;
        if (suppressOpenToast)
            OpenToastShownKeys.TryAdd(key, 0);
    }

    /// <summary>
    /// Activates an Office document as the current foreground document and syncs its per-file Online Lookup state.
    /// When opening a file saved with Online Lookup ON (and not policy-locked), emits a non-blocking
    /// func_SMILES2IMG toast once per file open.
    /// </summary>
    public static bool ActivateDocument(
        string? documentKey,
        string? displayName,
        bool? storedOnlineState,
        bool forceReplaceState = false,
        bool showOpenToastIfOnline = false)
    {
        if (string.IsNullOrWhiteSpace(documentKey))
        {
            SetNoActiveDocument();
            return false;
        }

        var key = documentKey!.Trim();
        var name = string.IsNullOrWhiteSpace(displayName) ? key : displayName!.Trim();

        bool isOnlineNow;
        bool docTransitionedToOnline;
        bool shouldNotifyPolicyChanged;

        lock (Sync)
        {
            bool locked = IsPolicyLocked;
            bool prevActiveOnline = !locked && GetActiveOnlineLocked();
            bool activeChanged = !string.Equals(_activeDocumentKey, key, StringComparison.OrdinalIgnoreCase);

            bool hadState = DocumentOnlineStates.TryGetValue(key, out bool prevDocOnline);
            bool nextDocOnline;
            if (forceReplaceState)
                nextDocOnline = storedOnlineState ?? false;
            else if (storedOnlineState.HasValue)
                nextDocOnline = storedOnlineState.Value;
            else if (hadState)
                nextDocOnline = prevDocOnline;
            else
                nextDocOnline = false;

            DocumentOnlineStates[key] = nextDocOnline;
            _activeDocumentKey = key;
            _activeDocumentName = name;

            isOnlineNow = !locked && nextDocOnline;
            docTransitionedToOnline = isOnlineNow && (!hadState || !prevDocOnline);
            shouldNotifyPolicyChanged = activeChanged || prevActiveOnline != isOnlineNow || docTransitionedToOnline;
        }

        if (docTransitionedToOnline)
        {
            Interlocked.Increment(ref _onlineGeneration);
            try { PubChemResolver.ClearNegativeCaches(); } catch { }
        }

        if (shouldNotifyPolicyChanged)
            RaisePolicyChanged(isOnlineNow, docTransitionedToOnline);

        if (showOpenToastIfOnline && isOnlineNow && !SuppressToastForTest && OpenToastShownKeys.TryAdd(key, 0))
        {
            var targetLabel = string.IsNullOrWhiteSpace(name) ? "this file" : $"\"{name}\"";
            EmitWarningNotification(
                "Online Lookup: ON (This File)",
                $"Enabled by {targetLabel}. Turn OFF on SMILES ribbon for proprietary structures.",
                OpenFileToastDurationMs);
        }

        return isOnlineNow;
    }

    /// <summary>
    /// Updates the Online Lookup toggle for a specific document and persists it into its CustomXMLParts.
    /// </summary>
    public static bool SetDocumentOnlineLookup(
        string documentKey,
        string? displayName,
        object? documentObject,
        bool enabled,
        out bool persistedToDocument)
    {
        persistedToDocument = false;
        if (IsPolicyLocked)
            return false;

        if (string.IsNullOrWhiteSpace(documentKey))
            return SetStandaloneOnlineLookup(enabled);

        var key = documentKey.Trim();
        var name = string.IsNullOrWhiteSpace(displayName) ? key : displayName!.Trim();

        if (documentObject != null)
            persistedToDocument = SaveToCustomXmlParts(documentObject, enabled);

        bool isOnlineNow;
        bool transitionedToOnline;
        bool changed;

        lock (Sync)
        {
            bool locked = IsPolicyLocked;
            bool hadState = DocumentOnlineStates.TryGetValue(key, out bool prevDocOnline);
            bool wasDocOnline = !locked && hadState && prevDocOnline;
            bool activeChanged = !string.Equals(_activeDocumentKey, key, StringComparison.OrdinalIgnoreCase);

            DocumentOnlineStates[key] = enabled;
            _activeDocumentKey = key;
            _activeDocumentName = name;

            isOnlineNow = !locked && enabled;
            transitionedToOnline = !wasDocOnline && isOnlineNow;
            changed = activeChanged || !hadState || prevDocOnline != enabled;
        }

        if (enabled)
            OpenToastShownKeys.TryAdd(key, 0);
        else
            OpenToastShownKeys.TryRemove(key, out _);

        if (transitionedToOnline)
        {
            Interlocked.Increment(ref _onlineGeneration);
            try { PubChemResolver.ClearNegativeCaches(); } catch { }
        }

        if (changed || transitionedToOnline)
            RaisePolicyChanged(isOnlineNow, transitionedToOnline);

        return true;
    }

    public static void RenameDocumentState(string? oldKey, string? newKey, string? newDisplayName = null)
    {
        if (string.IsNullOrWhiteSpace(oldKey) || string.IsNullOrWhiteSpace(newKey))
            return;

        var oldTrim = oldKey!.Trim();
        var newTrim = newKey!.Trim();
        if (string.Equals(oldTrim, newTrim, StringComparison.OrdinalIgnoreCase))
        {
            lock (Sync)
            {
                if (string.Equals(_activeDocumentKey, newTrim, StringComparison.OrdinalIgnoreCase) &&
                    !string.IsNullOrWhiteSpace(newDisplayName))
                {
                    _activeDocumentName = newDisplayName!.Trim();
                }
            }
            return;
        }

        lock (Sync)
        {
            if (DocumentOnlineStates.TryRemove(oldTrim, out bool val))
                DocumentOnlineStates[newTrim] = val;
            if (OpenToastShownKeys.TryRemove(oldTrim, out byte shown))
                OpenToastShownKeys[newTrim] = shown;

            if (string.Equals(_activeDocumentKey, oldTrim, StringComparison.OrdinalIgnoreCase))
            {
                _activeDocumentKey = newTrim;
                _activeDocumentName = string.IsNullOrWhiteSpace(newDisplayName) ? newTrim : newDisplayName!.Trim();
            }
        }
    }

    public static void RemoveDocumentState(string? documentKey)
    {
        if (string.IsNullOrWhiteSpace(documentKey)) return;
        var key = documentKey!.Trim();
        DocumentOnlineStates.TryRemove(key, out _);
        OpenToastShownKeys.TryRemove(key, out _);

        bool shouldNotify = false;
        lock (Sync)
        {
            if (string.Equals(_activeDocumentKey, key, StringComparison.OrdinalIgnoreCase))
            {
                _activeDocumentKey = null;
                _activeDocumentName = null;
                if (_activeDocumentProvider != null)
                    _standaloneOnlineEnabled = false;
                shouldNotify = true;
            }
        }

        if (shouldNotify)
            RaisePolicyChanged(IsOnlineEnabled, false);
    }

    public static void PruneClosedDocuments(IEnumerable<string> openDocumentKeys)
    {
        var openSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (openDocumentKeys != null)
        {
            foreach (var k in openDocumentKeys)
            {
                if (!string.IsNullOrWhiteSpace(k))
                    openSet.Add(k.Trim());
            }
        }

        foreach (var existing in DocumentOnlineStates.Keys)
        {
            if (!openSet.Contains(existing))
                DocumentOnlineStates.TryRemove(existing, out _);
        }

        foreach (var shown in OpenToastShownKeys.Keys)
        {
            if (!openSet.Contains(shown))
                OpenToastShownKeys.TryRemove(shown, out _);
        }

        bool clearedActive = false;
        lock (Sync)
        {
            if (!string.IsNullOrEmpty(_activeDocumentKey) && !openSet.Contains(_activeDocumentKey!))
            {
                _activeDocumentKey = null;
                _activeDocumentName = null;
                if (_activeDocumentProvider != null)
                    _standaloneOnlineEnabled = false;
                clearedActive = true;
            }
        }

        if (clearedActive)
            RaisePolicyChanged(IsOnlineEnabled, false);
    }

    public static void SetNoActiveDocument()
    {
        bool wasOnline;
        bool hadActive;
        lock (Sync)
        {
            wasOnline = !IsPolicyLocked && GetActiveOnlineLocked();
            hadActive = !string.IsNullOrEmpty(_activeDocumentKey);
            _activeDocumentKey = null;
            _activeDocumentName = null;
            if (_activeDocumentProvider != null)
                _standaloneOnlineEnabled = false;
        }

        bool isOnlineNow = IsOnlineEnabled;
        if (hadActive || wasOnline != isOnlineNow)
            RaisePolicyChanged(isOnlineNow, false);
    }

    private static bool GetActiveOnlineLocked()
    {
        if (!string.IsNullOrEmpty(_activeDocumentKey))
            return DocumentOnlineStates.TryGetValue(_activeDocumentKey!, out var enabled) && enabled;
        return _standaloneOnlineEnabled;
    }
}
