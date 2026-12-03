using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using Microsoft.Win32;
using Smiles2Img.Notifications;

namespace Smiles2Img;

/// <summary>
/// Central privacy &amp; network policy controller for func_SMILES2IMG (Excel, Word, PowerPoint).
/// Defaults to Online Lookup OFF (Offline Mode) so proprietary chemical structures (SMILES)
/// are never transmitted to external servers without explicit user opt-in.
/// Supports enterprise lock via SMILES2IMG_OFFLINE=1 or HKLM/HKCU GPO registry,
/// per-user persistence in %LOCALAPPDATA%\Smiles2Img\settings.json, and live multi-host sync.
/// </summary>
public static class NetworkPolicyManager
{
    public const string EnvOfflineVar = "SMILES2IMG_OFFLINE";
    private const string PolicyRegSubKey = @"SOFTWARE\Policies\func_SMILES2IMG";
    private const string PolicyRegValueName = "OfflineOnly";
    private const string SettingsFileName = "settings.json";
    private const string SettingsMutexName = @"Local\func_SMILES2IMG_SettingsMutex";
    private const long ReloadThrottleTicks = TimeSpan.TicksPerMillisecond * 400;
    private const long ToastCooldownTicks = TimeSpan.TicksPerSecond * 30;

    private static readonly object Sync = new();
    private static readonly JavaScriptSerializer Serializer = new();

    private static bool _loaded;
    private static bool _onlineLookupEnabled; // Default: false (Offline by default)
    private static bool _allowPubChemLookup = true;
    private static bool _allowMolstarRemoteFetch = true;
    private static bool _allowUpdateCheck = true;
    private static DateTime _lastKnownWriteUtc = DateTime.MinValue;
    private static long _lastStatCheckUtcTicks;
    private static int _onlineGeneration;
    private static long _lastBlockedToastUtcTicks;

    // Multi-host real-time sync watcher
    private static FileSystemWatcher? _watcher;
    private static Timer? _watcherDebounceTimer;

    // Test isolation seams (internal only)
    private static string? _customSettingsPath;
    private static bool? _testEnvOfflineOverride;
    private static bool? _testGpoOfflineOverride;
    internal static bool SuppressToastForTest { get; set; }

    /// <summary>
    /// Raised whenever effective network policy changes (either locally or synced from another Office host).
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

    public static bool IsOnlineEnabled
    {
        get
        {
            if (IsPolicyLocked) return false;
            EnsureFreshSettings();
            lock (Sync) return _onlineLookupEnabled;
        }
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
    /// Starts watching %LOCALAPPDATA%\Smiles2Img\settings.json so toggling Online Lookup in one
    /// Office host (Excel/Word/PowerPoint) immediately notifies all other running Office hosts.
    /// Safe to call multiple times.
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
    {
        if (IsPolicyLocked)
            return false;

        return UpdateSettings(onlineEnabled: enabled, allowPubChem: null, allowMolstar: null, allowUpdates: null);
    }

    public static bool SetGranularPreferences(
        bool? allowPubChem = null,
        bool? allowMolstarRemoteFetch = null,
        bool? allowUpdateCheck = null)
    {
        return UpdateSettings(
            onlineEnabled: null,
            allowPubChem: allowPubChem,
            allowMolstar: allowMolstarRemoteFetch,
            allowUpdates: allowUpdateCheck);
    }

    private static bool UpdateSettings(
        bool? onlineEnabled,
        bool? allowPubChem,
        bool? allowMolstar,
        bool? allowUpdates)
    {
        EnsureFreshSettings();

        bool wasOnline;
        bool isOnlineNow;
        bool changed;

        lock (Sync)
        {
            bool locked = IsPolicyLocked;
            wasOnline = !locked && _onlineLookupEnabled;

            bool newOnline = onlineEnabled ?? _onlineLookupEnabled;
            bool newPubChem = allowPubChem ?? _allowPubChemLookup;
            bool newMolstar = allowMolstar ?? _allowMolstarRemoteFetch;
            bool newUpdates = allowUpdates ?? _allowUpdateCheck;

            changed = newOnline != _onlineLookupEnabled ||
                      newPubChem != _allowPubChemLookup ||
                      newMolstar != _allowMolstarRemoteFetch ||
                      newUpdates != _allowUpdateCheck;

            _onlineLookupEnabled = newOnline;
            _allowPubChemLookup = newPubChem;
            _allowMolstarRemoteFetch = newMolstar;
            _allowUpdateCheck = newUpdates;
            _loaded = true;

            SaveSettingsAtomicLocked();
            isOnlineNow = !locked && _onlineLookupEnabled;
        }

        bool transitionedToOnline = !wasOnline && isOnlineNow;
        if (transitionedToOnline)
        {
            Interlocked.Increment(ref _onlineGeneration);
            try { Rendering.PubChemResolver.ClearNegativeCaches(); } catch { }
        }

        if (changed || transitionedToOnline)
            RaisePolicyChanged(isOnlineNow, transitionedToOnline);

        return true;
    }

    internal static void ReloadFromDiskAndNotify()
    {
        bool wasOnline;
        bool isOnlineNow;
        bool changed;

        lock (Sync)
        {
            bool locked = IsPolicyLocked;
            wasOnline = !locked && _onlineLookupEnabled;
            changed = LoadSettingsFromDiskLocked(force: true);
            isOnlineNow = !locked && _onlineLookupEnabled;
        }

        bool transitionedToOnline = !wasOnline && isOnlineNow;
        if (transitionedToOnline)
        {
            Interlocked.Increment(ref _onlineGeneration);
            try { Rendering.PubChemResolver.ClearNegativeCaches(); } catch { }
        }

        if (changed)
            RaisePolicyChanged(isOnlineNow, transitionedToOnline);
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

        bool wasOnline;
        bool isOnlineNow;
        bool changed;

        lock (Sync)
        {
            nowTicks = DateTime.UtcNow.Ticks;
            if (_loaded && (nowTicks - _lastStatCheckUtcTicks) < ReloadThrottleTicks)
                return;

            Volatile.Write(ref _lastStatCheckUtcTicks, nowTicks);
            bool locked = IsPolicyLocked;
            wasOnline = _loaded && !locked && _onlineLookupEnabled;
            changed = LoadSettingsFromDiskLocked(force: !_loaded);
            isOnlineNow = !locked && _onlineLookupEnabled;
        }

        if (changed)
        {
            bool transitionedToOnline = !wasOnline && isOnlineNow;
            if (transitionedToOnline)
            {
                Interlocked.Increment(ref _onlineGeneration);
                try { Rendering.PubChemResolver.ClearNegativeCaches(); } catch { }
            }
            RaisePolicyChanged(isOnlineNow, transitionedToOnline);
        }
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

        bool prevOnline = _onlineLookupEnabled;
        bool prevPubChem = _allowPubChemLookup;
        bool prevMolstar = _allowMolstarRemoteFetch;
        bool prevUpdates = _allowUpdateCheck;

        bool nextOnline = false;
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
                    if (TryGetBool(dict, "onlineLookupEnabled", out var onlineVal))
                        nextOnline = onlineVal;
                    else if (TryGetBool(dict, "offlineOnly", out var offlineVal))
                        nextOnline = !offlineVal;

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
        _onlineLookupEnabled = nextOnline;
        _allowPubChemLookup = nextPubChem;
        _allowMolstarRemoteFetch = nextMolstar;
        _allowUpdateCheck = nextUpdates;
        _lastKnownWriteUtc = writeUtc;
        _loaded = true;

        return wasLoaded && (
            prevOnline != _onlineLookupEnabled ||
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
                ["onlineLookupEnabled"] = _onlineLookupEnabled,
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
    /// external requests only when Online Lookup and Mol* Remote Fetch are enabled.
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
    public static string GetPubChemBlockedMessage(string? query = null)
    {
        var subject = string.IsNullOrWhiteSpace(query) ? "External lookup" : $"\"{query!.Trim()}\"";
        if (IsPolicyLocked)
            return $"{subject} blocked by administrator policy ({PolicyLockReason}).";
        if (!IsOnlineEnabled)
            return $"{subject} blocked (Online Lookup is OFF). Enable Online Lookup on the SMILES ribbon.";
        if (!AllowPubChemLookup)
            return $"{subject} blocked (PubChem Lookup disabled in About -> Network & Privacy).";
        return "";
    }

    /// <summary>
    /// Logs a blocked worksheet formula lookup to Diagnostics and emits at most one non-intrusive
    /// toast per cooldown window so bulk formula drags never spam popups.
    /// </summary>
    public static void NotifyFormulaLookupBlocked(string functionName, string query)
    {
        var msg = GetPubChemBlockedMessage(query);
        DiagnosticLog.Warn("OfflineMode", $"{functionName}: {msg}");

        if (SuppressToastForTest) return;

        long now = DateTime.UtcNow.Ticks;
        long prev = Volatile.Read(ref _lastBlockedToastUtcTicks);
        if (now - prev >= ToastCooldownTicks &&
            Interlocked.CompareExchange(ref _lastBlockedToastUtcTicks, now, prev) == prev)
        {
            string toastTitle = IsPolicyLocked ? "Offline Policy Active" : "Online Lookup OFF";
            string toastBody = IsPolicyLocked
                ? $"Blocked by {PolicyLockReason}"
                : $"'{query}' skipped. Enable Online Lookup on SMILES ribbon.";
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
            ? "Online Lookup: ON (External APIs Active)"
            : "Online Lookup: OFF (Offline Mode Active)";
    }

    public static string GetRibbonSupertip()
    {
        if (IsPolicyLocked)
        {
            return $"External network access is locked OFF by {PolicyLockReason}.\n\n" +
                   "All 2D Indigo rendering, Ketcher editing, built-in 104-compound catalog, local 30-day cache, and local Mol* .pdb/.cif files remain 100% available offline.";
        }

        if (IsOnlineEnabled)
        {
            return "External network lookups are ENABLED (PubChem Name/SMILES, RCSB PDB / AlphaFold 3D fetch, GitHub update check).\n\n" +
                   "Click to turn OFF and block all external requests for proprietary structures.";
        }

        return "Offline Mode is active (default). No chemical structures (SMILES) or requests are sent to external servers.\n\n" +
               "Click to enable Online Lookup for unlisted PubChem names, RCSB/AlphaFold 3D structures, and update checks. In Excel, #N/A name formulas recalculate automatically when enabled.";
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
        private readonly string? _ownedTempFile;

        public IsolatedTestScope(string? tempSettingsPath, bool? envOfflineOverride, bool? gpoOfflineOverride)
        {
            lock (Sync)
            {
                _prevCustomPath = _customSettingsPath;
                _prevEnv = _testEnvOfflineOverride;
                _prevGpo = _testGpoOfflineOverride;
                _prevSuppressToast = SuppressToastForTest;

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
