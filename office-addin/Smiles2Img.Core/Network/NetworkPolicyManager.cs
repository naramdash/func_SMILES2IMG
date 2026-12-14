using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Threading;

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
public static partial class NetworkPolicyManager
{
    public const string EnvOfflineVar = EnterprisePolicyLock.EnvOfflineVar;
    public const string CustomXmlNamespace = CustomXmlPolicyStorage.Namespace;
    private const long ReloadThrottleTicks = TimeSpan.TicksPerMillisecond * 400;
    private const long ToastCooldownTicks = TimeSpan.TicksPerSecond * 30;
    private const int OpenFileToastDurationMs = 4500;

    private static readonly object Sync = new();

    // Per-document Online Lookup map (thread-safe for Excel UDF calculation threads without COM calls).
    private static readonly ConcurrentDictionary<string, bool> DocumentOnlineStates = new(StringComparer.OrdinalIgnoreCase);
    private static readonly ConcurrentDictionary<string, byte> OpenToastShownKeys = new(StringComparer.OrdinalIgnoreCase);

    private static string? _activeDocumentKey;
    private static string? _activeDocumentName;
    private static Func<ActiveDocumentContext?>? _activeDocumentProvider;
    private static bool _standaloneOnlineEnabled; // Default: false (used when no Office document is attached, e.g., tests/scripts)

    // Per-user granular service preferences (persisted in %LOCALAPPDATA%\Smiles2Img\settings.json)
    private static volatile bool _loaded;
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
    private static volatile string? _customSettingsPath;
    private static bool? _testEnvOfflineOverride;
    private static bool? _testGpoOfflineOverride;
    internal static bool SuppressToastForTest { get; set; }

    /// <summary>
    /// Optional UI notification sink invoked for non-blocking warnings (e.g. file opened with Online Lookup ON,
    /// or worksheet formula lookup blocked by Offline Mode). Registered by host add-ins so the Network layer
    /// remains decoupled from WinForms UI.
    /// </summary>
    public static Action<string, string, int?>? WarningNotificationSink { get; set; }

    private static void EmitWarningNotification(string title, string message, int? durationMs = null)
    {
        if (SuppressToastForTest) return;
        try { WarningNotificationSink?.Invoke(title, message, durationMs); }
        catch { }
    }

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

        return NetworkPreferencesStore.GetDefaultPath();
    }

    /// <summary>
    /// Registers a host callback that resolves the currently active Office document
    /// (Workbook / Document / Presentation) so UI toggles in AboutDialog, PasteStructure,
    /// and Ribbon commands all persist per-file policy directly into the active file's CustomXMLParts.
    /// </summary>
    public static void RegisterActiveDocumentProvider(Func<ActiveDocumentContext?>? provider)
    {
        lock (Sync)
        {
            _activeDocumentProvider = provider;
        }
    }

    // ================= CustomXMLParts Serialization (delegated to CustomXmlPolicyStorage) =================

    public static string BuildPolicyXml(bool onlineEnabled) => CustomXmlPolicyStorage.BuildPolicyXml(onlineEnabled);

    public static bool TryParsePolicyXml(string? xml, out bool onlineEnabled)
        => CustomXmlPolicyStorage.TryParsePolicyXml(xml, out onlineEnabled);

    public static bool? LoadFromCustomXmlParts(object? document) => CustomXmlPolicyStorage.Load(document);

    public static bool SaveToCustomXmlParts(object? document, bool onlineEnabled)
        => CustomXmlPolicyStorage.Save(document, onlineEnabled);

    internal static bool IsWatcherRunning
    {
        get
        {
            lock (Sync)
                return _watcher != null;
        }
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
            _watcher = NetworkPreferencesStore.TryCreateWatcher(
                GetSettingsFilePath(),
                () =>
                {
                    if (!IsWatcherRunning) return;
                    ReloadFromDiskAndNotify();
                },
                out var timer);
            if (timer != null)
                _watcherDebounceTimer = timer;
        }
    }

    /// <summary>
    /// Stops and disposes the settings.json FileSystemWatcher and debounce timer on Office shutdown.
    /// Idempotent and safe to restart later via <see cref="EnsureWatcherStarted"/>.
    /// </summary>
    public static void StopWatcher()
    {
        FileSystemWatcher? watcher;
        Timer? timer;
        lock (Sync)
        {
            watcher = _watcher;
            timer = _watcherDebounceTimer;
            _watcher = null;
            _watcherDebounceTimer = null;
        }

        if (watcher != null)
        {
            try { watcher.EnableRaisingEvents = false; } catch { }
            try { watcher.Dispose(); } catch { }
        }

        if (timer != null)
        {
            try { timer.Change(Timeout.Infinite, Timeout.Infinite); } catch { }
            try { timer.Dispose(); } catch { }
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

        CompletePreferenceTransition(isOnlineNow, changed || pubChemReEnabled, pubChemReEnabled);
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

        CompletePreferenceTransition(isOnlineNow, changed, pubChemReEnabled);
    }

    private static void CompletePreferenceTransition(bool isOnlineNow, bool shouldRaiseChanged, bool pubChemReEnabled)
    {
        if (pubChemReEnabled)
        {
            Interlocked.Increment(ref _onlineGeneration);
            try { PubChemResolver.ClearNegativeCaches(); } catch { }
        }

        if (shouldRaiseChanged)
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

        if (changed)
        {
            if (pubChemReEnabled)
            {
                Interlocked.Increment(ref _onlineGeneration);
                try { PubChemResolver.ClearNegativeCaches(); } catch { }
            }
            // Dispatch asynchronously so read-only property getters called from Excel UDF calc threads
            // never synchronously re-enter UI Ribbon/Event handlers.
            ThreadPool.QueueUserWorkItem(_ => RaisePolicyChanged(isOnlineNow, pubChemReEnabled));
        }
    }

    private static bool LoadSettingsFromDiskLocked(bool force)
    {
        var path = GetSettingsFilePath();
        var writeUtc = NetworkPreferencesStore.GetWriteTimestampUtc(path);

        if (!force && _loaded && writeUtc == _lastKnownWriteUtc)
            return false;

        bool prevPubChem = _allowPubChemLookup;
        bool prevMolstar = _allowMolstarRemoteFetch;
        bool prevUpdates = _allowUpdateCheck;

        var prefs = writeUtc != DateTime.MinValue
            ? NetworkPreferencesStore.Read(path)
            : NetworkGranularPreferences.Defaults;

        bool wasLoaded = _loaded;
        _allowPubChemLookup = prefs.AllowPubChemLookup;
        _allowMolstarRemoteFetch = prefs.AllowMolstarRemoteFetch;
        _allowUpdateCheck = prefs.AllowUpdateCheck;
        _lastKnownWriteUtc = writeUtc;
        _loaded = true;

        return wasLoaded && (
            prevPubChem != _allowPubChemLookup ||
            prevMolstar != _allowMolstarRemoteFetch ||
            prevUpdates != _allowUpdateCheck);
    }

    private static void SaveSettingsAtomicLocked()
    {
        var prefs = new NetworkGranularPreferences(_allowPubChemLookup, _allowMolstarRemoteFetch, _allowUpdateCheck);
        var savedUtc = NetworkPreferencesStore.SaveAtomic(GetSettingsFilePath(), prefs);
        if (savedUtc.HasValue)
        {
            _lastKnownWriteUtc = savedUtc.Value;
            Volatile.Write(ref _lastStatCheckUtcTicks, DateTime.UtcNow.Ticks);
        }
    }

    private static bool TryGetPolicyLockReason(out string reason)
        => EnterprisePolicyLock.TryGetLockReason(_testEnvOfflineOverride, _testGpoOfflineOverride, out reason);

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
        private readonly bool _hadWatcher;
        private readonly string? _prevCustomPath;
        private readonly bool? _prevEnv;
        private readonly bool? _prevGpo;
        private readonly bool _prevSuppressToast;
        private readonly Action<string, string, int?>? _prevWarningSink;
        private readonly string? _prevActiveKey;
        private readonly string? _prevActiveName;
        private readonly Func<ActiveDocumentContext?>? _prevProvider;
        private readonly bool _prevStandaloneOnline;
        private readonly KeyValuePair<string, bool>[] _prevDocStates;
        private readonly string[] _prevShownKeys;
        private readonly string? _ownedTempFile;

        public IsolatedTestScope(string? tempSettingsPath, bool? envOfflineOverride, bool? gpoOfflineOverride)
        {
            // Pause any live settings.json watcher so real user disk edits never bleed into isolated tests.
            _hadWatcher = IsWatcherRunning;
            if (_hadWatcher)
                StopWatcher();

            lock (Sync)
            {
                _prevCustomPath = _customSettingsPath;
                _prevEnv = _testEnvOfflineOverride;
                _prevGpo = _testGpoOfflineOverride;
                _prevSuppressToast = SuppressToastForTest;
                _prevWarningSink = WarningNotificationSink;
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
            StopWatcher();

            lock (Sync)
            {
                _customSettingsPath = _prevCustomPath;
                _testEnvOfflineOverride = _prevEnv;
                _testGpoOfflineOverride = _prevGpo;
                SuppressToastForTest = _prevSuppressToast;
                WarningNotificationSink = _prevWarningSink;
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

            if (_hadWatcher)
                EnsureWatcherStarted();

            if (_ownedTempFile != null)
            {
                try { if (File.Exists(_ownedTempFile)) File.Delete(_ownedTempFile); } catch { }
            }
        }
    }
}
