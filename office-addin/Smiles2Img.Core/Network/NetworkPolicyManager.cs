using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using System.Xml.Linq;
using Microsoft.Win32;
using Smiles2Img.UI;

namespace Smiles2Img.Network;

/// <summary>
/// Describes the currently active Office document (Excel Workbook, Word Document, or PowerPoint Presentation)
/// for per-file Online Lookup persistence inside OOXML CustomXMLParts.
/// </summary>
public sealed class ActiveDocumentContext
{
    public string Key { get; }
    public string DisplayName { get; }
    public object? DocumentObject { get; }

    public ActiveDocumentContext(string key, string displayName, object? documentObject)
    {
        Key = key;
        DisplayName = displayName;
        DocumentObject = documentObject;
    }
}

/// <summary>
/// Central privacy &amp; network policy controller for func_SMILES2IMG (Excel, Word, PowerPoint).
/// Online Lookup is stored per file inside each Office document's CustomXMLParts (identical across
/// Excel Workbooks, Word Documents, and PowerPoint Presentations) and defaults to OFF (Offline Mode)
/// for all new or untagged files so proprietary chemical structures are never transmitted externally
/// without explicit opt-in.
/// Supports enterprise lock via SMILES2IMG_OFFLINE=1 or HKLM/HKCU GPO registry,
/// and per-user granular service preferences in %LOCALAPPDATA%\Smiles2Img\settings.json.
/// </summary>
public static class NetworkPolicyManager
{
    public const string EnvOfflineVar = "SMILES2IMG_OFFLINE";
    public const string CustomXmlNamespace = "http://smiles2img.local/network-policy/v1";
    private const string CustomXmlRootName = "Smiles2ImgNetworkPolicy";
    private const string CustomXmlOnlineAttr = "onlineLookup";
    private const string PolicyRegSubKey = @"SOFTWARE\Policies\func_SMILES2IMG";
    private const string PolicyRegValueName = "OfflineOnly";
    private const string SettingsFileName = "settings.json";
    private const string SettingsMutexName = @"Local\func_SMILES2IMG_SettingsMutex";
    private const long ReloadThrottleTicks = TimeSpan.TicksPerMillisecond * 400;
    private const long ToastCooldownTicks = TimeSpan.TicksPerSecond * 30;
    private const int OpenFileToastDurationMs = 4500;

    private static readonly object Sync = new();
    private static readonly JavaScriptSerializer Serializer = new();

    // Per-document Online Lookup map (thread-safe for Excel UDF calculation threads without COM calls).
    private static readonly ConcurrentDictionary<string, bool> DocumentOnlineStates = new(StringComparer.OrdinalIgnoreCase);
    private static readonly ConcurrentDictionary<string, byte> OpenToastShownKeys = new(StringComparer.OrdinalIgnoreCase);

    private static string? _activeDocumentKey;
    private static string? _activeDocumentName;
    private static Func<ActiveDocumentContext?>? _activeDocumentProvider;
    private static bool _standaloneOnlineEnabled; // Default: false (used when no Office document is attached, e.g., tests/scripts)

    // Per-user granular service preferences (persisted in %LOCALAPPDATA%\Smiles2Img\settings.json)
    private static bool _loaded;
    private static bool _allowPubChemLookup = true;
    private static bool _allowMolstarRemoteFetch = true;
    private static bool _allowUpdateCheck = true;
    private static DateTime _lastKnownWriteUtc = DateTime.MinValue;
    private static long _lastStatCheckUtcTicks;
    private static int _onlineGeneration;
    private static long _lastBlockedToastUtcTicks;

    // Multi-host real-time sync watcher for granular service preferences
    private static FileSystemWatcher? _watcher;
    private static Timer? _watcherDebounceTimer;

    // Test isolation seams (internal only)
    private static string? _customSettingsPath;
    private static bool? _testEnvOfflineOverride;
    private static bool? _testGpoOfflineOverride;
    internal static bool SuppressToastForTest { get; set; }

    /// <summary>
    /// Raised whenever effective network policy changes for the active document or granular preferences.
    /// Arguments: (bool isOnlineNow, bool transitionedToOnline).
    /// </summary>
    public static event Action<bool, bool>? PolicyChanged;

    /// <summary>
    /// Monotonically incremented each time effective Online Lookup transitions from OFF to ON.
    /// Used as an Excel-DNA RTD async cache discriminator so stale offline #N/A results never stick.
    /// </summary>
    public static int OnlineGeneration => Volatile.Read(ref _onlineGeneration);

    public static bool IsPolicyLocked => TryGetPolicyLockReason(out _);

    public static string PolicyLockReason => TryGetPolicyLockReason(out var reason) ? reason : "";

    public static string? ActiveDocumentKey
    {
        get { lock (Sync) return _activeDocumentKey; }
    }

    public static string? ActiveDocumentName
    {
        get { lock (Sync) return _activeDocumentName; }
    }

    public static bool HasActiveDocument
    {
        get { lock (Sync) return !string.IsNullOrEmpty(_activeDocumentKey); }
    }

    public static bool IsOnlineEnabled
    {
        get
        {
            if (IsPolicyLocked) return false;
            string? activeKey;
            bool standalone;
            lock (Sync)
            {
                activeKey = _activeDocumentKey;
                standalone = _standaloneOnlineEnabled;
            }
            if (!string.IsNullOrEmpty(activeKey))
                return DocumentOnlineStates.TryGetValue(activeKey!, out var enabled) && enabled;
            return standalone;
        }
    }

    public static bool IsOnlineEnabledForDocument(string? documentKey)
    {
        if (IsPolicyLocked) return false;
        if (string.IsNullOrWhiteSpace(documentKey))
            return IsOnlineEnabled;
        return DocumentOnlineStates.TryGetValue(documentKey!.Trim(), out var enabled) && enabled;
    }

    public static bool IsOffline => !IsOnlineEnabled;

    public static bool AllowPubChemLookup
    {
        get
        {
            EnsureFreshSettings();
            lock (Sync) return _allowPubChemLookup;
        }
    }

    public static bool AllowMolstarRemoteFetch
    {
        get
        {
            EnsureFreshSettings();
            lock (Sync) return _allowMolstarRemoteFetch;
        }
    }

    public static bool AllowUpdateCheck
    {
        get
        {
            EnsureFreshSettings();
            lock (Sync) return _allowUpdateCheck;
        }
    }

    public static bool CanUsePubChem => IsOnlineEnabled && AllowPubChemLookup;
    public static bool CanUsePubChemForDocument(string? documentKey) => IsOnlineEnabledForDocument(documentKey) && AllowPubChemLookup;
    public static bool CanUseMolstarRemoteFetch => IsOnlineEnabled && AllowMolstarRemoteFetch;
    public static bool CanCheckUpdates => IsOnlineEnabled && AllowUpdateCheck;

    public static string GetSettingsFilePath()
    {
        if (!string.IsNullOrWhiteSpace(_customSettingsPath))
            return _customSettingsPath!;

        var dir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "Smiles2Img");
        return Path.Combine(dir, SettingsFileName);
    }

    /// <summary>
    /// Registers a host callback that resolves the currently active Office document
    /// (Workbook / Document / Presentation) so UI toggles in AboutDialog, QuickInsert,
    /// and Ribbon commands all persist per-file policy directly into the active file's CustomXMLParts.
    /// </summary>
    public static void RegisterActiveDocumentProvider(Func<ActiveDocumentContext?>? provider)
    {
        lock (Sync)
        {
            _activeDocumentProvider = provider;
        }
    }

    // ================= CustomXMLParts Serialization (Excel / Word / PowerPoint) =================

    public static string BuildPolicyXml(bool onlineEnabled)
    {
        var doc = new XDocument(
            new XElement(XName.Get(CustomXmlRootName, CustomXmlNamespace),
                new XAttribute(CustomXmlOnlineAttr, onlineEnabled ? "true" : "false")));
        return doc.ToString(SaveOptions.DisableFormatting);
    }

    public static bool TryParsePolicyXml(string? xml, out bool onlineEnabled)
    {
        onlineEnabled = false;
        if (string.IsNullOrWhiteSpace(xml)) return false;
        try
        {
            var xdoc = XDocument.Parse(xml!);
            var root = xdoc.Root;
            if (root == null || !string.Equals(root.Name.LocalName, CustomXmlRootName, StringComparison.OrdinalIgnoreCase))
                return false;

            var attr = root.Attribute(CustomXmlOnlineAttr)?.Value?.Trim();
            if (string.Equals(attr, "true", StringComparison.OrdinalIgnoreCase) || attr == "1")
            {
                onlineEnabled = true;
                return true;
            }
            if (string.Equals(attr, "false", StringComparison.OrdinalIgnoreCase) || attr == "0")
            {
                onlineEnabled = false;
                return true;
            }
        }
        catch { }
        return false;
    }

    /// <summary>
    /// Reads the per-file Online Lookup preference from an Office document's CustomXMLParts.
    /// Works identically across Excel Workbooks, Word Documents, and PowerPoint Presentations.
    /// Returns null when absent (which defaults to OFF).
    /// </summary>
    public static bool? LoadFromCustomXmlParts(object? document)
    {
        if (document == null) return null;
        try
        {
            dynamic doc = document;
            dynamic? xmlParts = doc.CustomXMLParts;
            if (xmlParts == null) return null;

            dynamic? parts = xmlParts.SelectByNamespace(CustomXmlNamespace);
            if (parts == null) return null;

            int count = (int)parts.Count;
            for (int i = count; i >= 1; i--)
            {
                object? pObj = parts.Item(i);
                if (pObj == null) continue;
                string? xml = Convert.ToString((object?)((dynamic)pObj).XML);
                if (TryParsePolicyXml(xml, out bool parsed))
                    return parsed;
            }
        }
        catch (Exception ex)
        {
            DiagnosticLog.Warn("NetworkPolicy", "Failed to load policy from CustomXMLParts: " + ex.Message);
        }
        return null;
    }

    /// <summary>
    /// Writes (when true) or removes (when false) the per-file Online Lookup XML part in an
    /// Office document's CustomXMLParts (Excel Workbook, Word Document, or PowerPoint Presentation).
    /// Removing the part when OFF keeps offline documents clean without extra CustomXML.
    /// </summary>
    public static bool SaveToCustomXmlParts(object? document, bool onlineEnabled)
    {
        if (document == null) return false;
        try
        {
            dynamic doc = document;
            dynamic? xmlParts = doc.CustomXMLParts;
            if (xmlParts == null) return false;

            try
            {
                dynamic? parts = xmlParts.SelectByNamespace(CustomXmlNamespace);
                if (parts != null)
                {
                    int count = (int)parts.Count;
                    for (int i = count; i >= 1; i--)
                    {
                        object? pObj = parts.Item(i);
                        if (pObj != null)
                            ((dynamic)pObj).Delete();
                    }
                }
            }
            catch { }

            if (onlineEnabled)
                xmlParts.Add(BuildPolicyXml(true));

            return true;
        }
        catch (Exception ex)
        {
            DiagnosticLog.Warn("NetworkPolicy", "Failed to save policy to CustomXMLParts: " + ex.Message);
            return false;
        }
    }

    // ================= Per-Document Lifecycle Tracking =================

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
            MoleculeNotification.NotifyWarning(
                "Online Lookup: ON (This File)",
                $"Enabled by {targetLabel}. Turn OFF on SMILES ribbon for proprietary structures.",
                durationMs: OpenFileToastDurationMs);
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

    /// <summary>
    /// Starts watching %LOCALAPPDATA%\Smiles2Img\settings.json so per-user granular service
    /// preferences stay synchronized across running Office hosts. Safe to call multiple times.
    /// </summary>
    public static void EnsureWatcherStarted()
    {
        lock (Sync)
        {
            if (_watcher != null) return;
            try
            {
                var path = GetSettingsFilePath();
                var dir = Path.GetDirectoryName(path);
                var fileName = Path.GetFileName(path);
                if (string.IsNullOrWhiteSpace(dir) || string.IsNullOrWhiteSpace(fileName))
                    return;

                Directory.CreateDirectory(dir!);
                _watcherDebounceTimer ??= new Timer(_ => ReloadFromDiskAndNotify(), null, Timeout.Infinite, Timeout.Infinite);

                var fsw = new FileSystemWatcher(dir!, fileName!)
                {
                    NotifyFilter = NotifyFilters.LastWrite | NotifyFilters.CreationTime | NotifyFilters.FileName | NotifyFilters.Size,
                    IncludeSubdirectories = false,
                    EnableRaisingEvents = true
                };
                FileSystemEventHandler onFsEvent = (_, _) =>
                {
                    try { _watcherDebounceTimer?.Change(120, Timeout.Infinite); } catch { }
                };
                RenamedEventHandler onRenamed = (_, _) =>
                {
                    try { _watcherDebounceTimer?.Change(120, Timeout.Infinite); } catch { }
                };
                fsw.Changed += onFsEvent;
                fsw.Created += onFsEvent;
                fsw.Deleted += onFsEvent;
                fsw.Renamed += onRenamed;
                _watcher = fsw;
            }
            catch { }
        }
    }

    public static bool SetOnlineLookupEnabled(bool enabled)
        => SetOnlineLookupEnabled(enabled, out _);

    public static bool SetOnlineLookupEnabled(bool enabled, out bool persistedToDocument)
    {
        persistedToDocument = false;
        if (IsPolicyLocked)
            return false;

        Func<ActiveDocumentContext?>? provider;
        lock (Sync) provider = _activeDocumentProvider;

        ActiveDocumentContext? activeDoc = null;
        if (provider != null)
        {
            try { activeDoc = provider(); }
            catch { }
        }

        if (activeDoc != null && !string.IsNullOrWhiteSpace(activeDoc.Key))
            return SetDocumentOnlineLookup(activeDoc.Key, activeDoc.DisplayName, activeDoc.DocumentObject, enabled, out persistedToDocument);

        string? trackedKey;
        string? trackedName;
        lock (Sync)
        {
            trackedKey = _activeDocumentKey;
            trackedName = _activeDocumentName;
        }
        if (!string.IsNullOrEmpty(trackedKey))
            return SetDocumentOnlineLookup(trackedKey!, trackedName, documentObject: null, enabled, out persistedToDocument);

        return SetStandaloneOnlineLookup(enabled);
    }

    private static bool SetStandaloneOnlineLookup(bool enabled)
    {
        bool wasOnline;
        bool isOnlineNow;
        bool changed;

        lock (Sync)
        {
            bool locked = IsPolicyLocked;
            wasOnline = !locked && _standaloneOnlineEnabled;
            changed = enabled != _standaloneOnlineEnabled;
            _standaloneOnlineEnabled = enabled;
            isOnlineNow = !locked && _standaloneOnlineEnabled;
        }

        bool transitionedToOnline = !wasOnline && isOnlineNow;
        if (transitionedToOnline)
        {
            Interlocked.Increment(ref _onlineGeneration);
            try { PubChemResolver.ClearNegativeCaches(); } catch { }
        }

        if (changed || transitionedToOnline)
            RaisePolicyChanged(isOnlineNow, transitionedToOnline);

        return true;
    }

    public static bool SetGranularPreferences(
        bool? allowPubChem = null,
        bool? allowMolstarRemoteFetch = null,
        bool? allowUpdateCheck = null)
    {
        EnsureFreshSettings();

        bool isOnlineNow;
        bool changed;
        bool pubChemReEnabled;

        lock (Sync)
        {
            bool locked = IsPolicyLocked;
            bool newPubChem = allowPubChem ?? _allowPubChemLookup;
            bool newMolstar = allowMolstarRemoteFetch ?? _allowMolstarRemoteFetch;
            bool newUpdates = allowUpdateCheck ?? _allowUpdateCheck;

            pubChemReEnabled = !locked && GetActiveOnlineLocked() && !_allowPubChemLookup && newPubChem;
            changed = newPubChem != _allowPubChemLookup ||
                      newMolstar != _allowMolstarRemoteFetch ||
                      newUpdates != _allowUpdateCheck;

            _allowPubChemLookup = newPubChem;
            _allowMolstarRemoteFetch = newMolstar;
            _allowUpdateCheck = newUpdates;
            _loaded = true;

            SaveSettingsAtomicLocked();
            isOnlineNow = !locked && GetActiveOnlineLocked();
        }

        if (pubChemReEnabled)
        {
            Interlocked.Increment(ref _onlineGeneration);
            try { PubChemResolver.ClearNegativeCaches(); } catch { }
        }

        if (changed || pubChemReEnabled)
            RaisePolicyChanged(isOnlineNow, pubChemReEnabled);

        return true;
    }

    internal static void ReloadFromDiskAndNotify()
    {
        bool isOnlineNow;
        bool changed;
        bool pubChemReEnabled;

        lock (Sync)
        {
            bool locked = IsPolicyLocked;
            bool prevPubChem = _allowPubChemLookup;
            changed = LoadSettingsFromDiskLocked(force: true);
            isOnlineNow = !locked && GetActiveOnlineLocked();
            pubChemReEnabled = isOnlineNow && !prevPubChem && _allowPubChemLookup;
        }

        if (pubChemReEnabled)
        {
            Interlocked.Increment(ref _onlineGeneration);
            try { PubChemResolver.ClearNegativeCaches(); } catch { }
        }

        if (changed)
            RaisePolicyChanged(isOnlineNow, pubChemReEnabled);
    }

    private static void RaisePolicyChanged(bool isOnlineNow, bool transitionedToOnline)
    {
        var handlers = PolicyChanged;
        if (handlers == null) return;
        foreach (Action<bool, bool> handler in handlers.GetInvocationList())
        {
            try { handler(isOnlineNow, transitionedToOnline); }
            catch { }
        }
    }

    private static void EnsureFreshSettings()
    {
        long nowTicks = DateTime.UtcNow.Ticks;
        if (_loaded && (nowTicks - Volatile.Read(ref _lastStatCheckUtcTicks)) < ReloadThrottleTicks)
            return;

        bool isOnlineNow;
        bool changed;
        bool pubChemReEnabled;

        lock (Sync)
        {
            nowTicks = DateTime.UtcNow.Ticks;
            if (_loaded && (nowTicks - _lastStatCheckUtcTicks) < ReloadThrottleTicks)
                return;

            Volatile.Write(ref _lastStatCheckUtcTicks, nowTicks);
            bool locked = IsPolicyLocked;
            bool prevPubChem = _allowPubChemLookup;
            changed = LoadSettingsFromDiskLocked(force: !_loaded);
            isOnlineNow = !locked && GetActiveOnlineLocked();
            pubChemReEnabled = isOnlineNow && !prevPubChem && _allowPubChemLookup;
        }

        if (pubChemReEnabled)
        {
            Interlocked.Increment(ref _onlineGeneration);
            try { PubChemResolver.ClearNegativeCaches(); } catch { }
        }

        if (changed)
            RaisePolicyChanged(isOnlineNow, pubChemReEnabled);
    }

    private static bool LoadSettingsFromDiskLocked(bool force)
    {
        var path = GetSettingsFilePath();
        DateTime writeUtc;
        try
        {
            writeUtc = File.Exists(path) ? File.GetLastWriteTimeUtc(path) : DateTime.MinValue;
        }
        catch
        {
            writeUtc = DateTime.MinValue;
        }

        if (!force && _loaded && writeUtc == _lastKnownWriteUtc)
            return false;

        bool prevPubChem = _allowPubChemLookup;
        bool prevMolstar = _allowMolstarRemoteFetch;
        bool prevUpdates = _allowUpdateCheck;

        bool nextPubChem = true;
        bool nextMolstar = true;
        bool nextUpdates = true;

        if (writeUtc != DateTime.MinValue)
        {
            try
            {
                var json = File.ReadAllText(path, Encoding.UTF8);
                var dict = Serializer.Deserialize<Dictionary<string, object>>(json);
                if (dict != null)
                {
                    if (TryGetBool(dict, "allowPubChemLookup", out var pubchemVal))
                        nextPubChem = pubchemVal;
                    if (TryGetBool(dict, "allowMolstarRemoteFetch", out var molstarVal))
                        nextMolstar = molstarVal;
                    if (TryGetBool(dict, "allowUpdateCheck", out var updateVal))
                        nextUpdates = updateVal;
                }
            }
            catch { }
        }

        bool wasLoaded = _loaded;
        _allowPubChemLookup = nextPubChem;
        _allowMolstarRemoteFetch = nextMolstar;
        _allowUpdateCheck = nextUpdates;
        _lastKnownWriteUtc = writeUtc;
        _loaded = true;

        return wasLoaded && (
            prevPubChem != _allowPubChemLookup ||
            prevMolstar != _allowMolstarRemoteFetch ||
            prevUpdates != _allowUpdateCheck);
    }

    private static void SaveSettingsAtomicLocked()
    {
        try
        {
            var path = GetSettingsFilePath();
            var dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrWhiteSpace(dir))
                Directory.CreateDirectory(dir!);

            var payload = new Dictionary<string, object>
            {
                ["allowPubChemLookup"] = _allowPubChemLookup,
                ["allowMolstarRemoteFetch"] = _allowMolstarRemoteFetch,
                ["allowUpdateCheck"] = _allowUpdateCheck
            };
            var json = Serializer.Serialize(payload);

            using var mutex = new Mutex(false, SettingsMutexName);
            bool acquired = false;
            try
            {
                try { acquired = mutex.WaitOne(1500); }
                catch (AbandonedMutexException) { acquired = true; }

                var tempPath = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
                try
                {
                    File.WriteAllText(tempPath, json, Encoding.UTF8);
                    if (File.Exists(path))
                        File.Replace(tempPath, path, null);
                    else
                        File.Move(tempPath, path);

                    _lastKnownWriteUtc = File.GetLastWriteTimeUtc(path);
                    Volatile.Write(ref _lastStatCheckUtcTicks, DateTime.UtcNow.Ticks);
                }
                finally
                {
                    try { if (File.Exists(tempPath)) File.Delete(tempPath); } catch { }
                }
            }
            finally
            {
                if (acquired)
                {
                    try { mutex.ReleaseMutex(); } catch { }
                }
            }
        }
        catch { }
    }

    private static bool TryGetBool(Dictionary<string, object> dict, string key, out bool value)
    {
        foreach (var kvp in dict)
        {
            if (string.Equals(kvp.Key, key, StringComparison.OrdinalIgnoreCase) && kvp.Value is bool b)
            {
                value = b;
                return true;
            }
        }
        value = false;
        return false;
    }

    private static bool TryGetPolicyLockReason(out string reason)
    {
        if (_testEnvOfflineOverride.HasValue)
        {
            if (_testEnvOfflineOverride.Value)
            {
                reason = $"Environment variable {EnvOfflineVar}=1";
                return true;
            }
        }
        else
        {
            var envVal = Environment.GetEnvironmentVariable(EnvOfflineVar);
            if (IsTruthyFlag(envVal))
            {
                reason = $"Environment variable {EnvOfflineVar}=1";
                return true;
            }
        }

        if (_testGpoOfflineOverride.HasValue)
        {
            if (_testGpoOfflineOverride.Value)
            {
                reason = "Administrator Policy (GPO OfflineOnly=1)";
                return true;
            }
            reason = "";
            return false;
        }

        if (IsRegistryOfflinePolicySet(Registry.LocalMachine))
        {
            reason = "Administrator Policy (HKLM GPO)";
            return true;
        }
        if (IsRegistryOfflinePolicySet(Registry.CurrentUser))
        {
            reason = "Administrator Policy (HKCU GPO)";
            return true;
        }

        reason = "";
        return false;
    }

    private static bool IsTruthyFlag(string? value)
    {
        if (string.IsNullOrWhiteSpace(value)) return false;
        var v = value!.Trim();
        return v == "1" ||
               string.Equals(v, "true", StringComparison.OrdinalIgnoreCase) ||
               string.Equals(v, "yes", StringComparison.OrdinalIgnoreCase) ||
               string.Equals(v, "on", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsRegistryOfflinePolicySet(RegistryKey root)
    {
        try
        {
            using var key = root.OpenSubKey(PolicyRegSubKey, writable: false);
            if (key == null) return false;
            var val = key.GetValue(PolicyRegValueName);
            if (val is int dword) return dword != 0;
            if (val is long qword) return qword != 0;
            if (val is string s) return IsTruthyFlag(s);
        }
        catch { }
        return false;
    }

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
            MoleculeNotification.NotifyWarning(toastTitle, toastBody);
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

    // ================= Test Isolation Helpers =================

    internal static IDisposable UseIsolatedTestScope(
        string? tempSettingsPath = null,
        bool? envOfflineOverride = false,
        bool? gpoOfflineOverride = false)
    {
        return new IsolatedTestScope(tempSettingsPath, envOfflineOverride, gpoOfflineOverride);
    }

    internal static void ResetToastCooldownForTest() =>
        Volatile.Write(ref _lastBlockedToastUtcTicks, 0);

    private sealed class IsolatedTestScope : IDisposable
    {
        private readonly string? _prevCustomPath;
        private readonly bool? _prevEnv;
        private readonly bool? _prevGpo;
        private readonly bool _prevSuppressToast;
        private readonly string? _prevActiveKey;
        private readonly string? _prevActiveName;
        private readonly Func<ActiveDocumentContext?>? _prevProvider;
        private readonly bool _prevStandaloneOnline;
        private readonly KeyValuePair<string, bool>[] _prevDocStates;
        private readonly string[] _prevShownKeys;
        private readonly string? _ownedTempFile;

        public IsolatedTestScope(string? tempSettingsPath, bool? envOfflineOverride, bool? gpoOfflineOverride)
        {
            lock (Sync)
            {
                _prevCustomPath = _customSettingsPath;
                _prevEnv = _testEnvOfflineOverride;
                _prevGpo = _testGpoOfflineOverride;
                _prevSuppressToast = SuppressToastForTest;
                _prevActiveKey = _activeDocumentKey;
                _prevActiveName = _activeDocumentName;
                _prevProvider = _activeDocumentProvider;
                _prevStandaloneOnline = _standaloneOnlineEnabled;
                _prevDocStates = new List<KeyValuePair<string, bool>>(DocumentOnlineStates).ToArray();
                _prevShownKeys = new List<string>(OpenToastShownKeys.Keys).ToArray();

                if (tempSettingsPath == null)
                {
                    _ownedTempFile = Path.Combine(Path.GetTempPath(), $"smiles2img_test_settings_{Guid.NewGuid():N}.json");
                    _customSettingsPath = _ownedTempFile;
                }
                else
                {
                    _customSettingsPath = tempSettingsPath;
                }

                _testEnvOfflineOverride = envOfflineOverride;
                _testGpoOfflineOverride = gpoOfflineOverride;
                SuppressToastForTest = true;

                DocumentOnlineStates.Clear();
                OpenToastShownKeys.Clear();
                _activeDocumentKey = null;
                _activeDocumentName = null;
                _activeDocumentProvider = null;
                _standaloneOnlineEnabled = false;

                // Reset state and reload cleanly from isolated path
                _loaded = false;
                _lastKnownWriteUtc = DateTime.MinValue;
                Volatile.Write(ref _lastStatCheckUtcTicks, 0);
                LoadSettingsFromDiskLocked(force: true);
            }
        }

        public void Dispose()
        {
            lock (Sync)
            {
                _customSettingsPath = _prevCustomPath;
                _testEnvOfflineOverride = _prevEnv;
                _testGpoOfflineOverride = _prevGpo;
                SuppressToastForTest = _prevSuppressToast;
                _activeDocumentKey = _prevActiveKey;
                _activeDocumentName = _prevActiveName;
                _activeDocumentProvider = _prevProvider;
                _standaloneOnlineEnabled = _prevStandaloneOnline;

                DocumentOnlineStates.Clear();
                foreach (var kvp in _prevDocStates)
                    DocumentOnlineStates[kvp.Key] = kvp.Value;
                OpenToastShownKeys.Clear();
                foreach (var k in _prevShownKeys)
                    OpenToastShownKeys[k] = 0;

                _loaded = false;
                _lastKnownWriteUtc = DateTime.MinValue;
                Volatile.Write(ref _lastStatCheckUtcTicks, 0);
                LoadSettingsFromDiskLocked(force: true);
            }

            if (_ownedTempFile != null)
            {
                try { if (File.Exists(_ownedTempFile)) File.Delete(_ownedTempFile); } catch { }
            }
        }
    }
}
