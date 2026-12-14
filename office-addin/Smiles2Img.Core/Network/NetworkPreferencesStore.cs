using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Threading;
using Smiles2Img.Common;

namespace Smiles2Img.Network;

public readonly struct NetworkGranularPreferences
{
    public bool AllowPubChemLookup { get; }
    public bool AllowMolstarRemoteFetch { get; }
    public bool AllowUpdateCheck { get; }

    public static NetworkGranularPreferences Defaults => new(true, true, true);

    public NetworkGranularPreferences(bool allowPubChemLookup, bool allowMolstarRemoteFetch, bool allowUpdateCheck)
    {
        AllowPubChemLookup = allowPubChemLookup;
        AllowMolstarRemoteFetch = allowMolstarRemoteFetch;
        AllowUpdateCheck = allowUpdateCheck;
    }
}

/// <summary>
/// Persists per-user granular network service preferences in %LOCALAPPDATA%\Smiles2Img\settings.json
/// with cross-process mutex-protected atomic writes and debounced FileSystemWatcher notifications.
/// </summary>
internal static class NetworkPreferencesStore
{
    private const string SettingsFileName = "settings.json";
    private const string SettingsMutexName = @"Local\func_SMILES2IMG_SettingsMutex";

    public static string GetDefaultPath()
    {
        var dir = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "Smiles2Img");
        return Path.Combine(dir, SettingsFileName);
    }

    public static DateTime GetWriteTimestampUtc(string path)
    {
        try
        {
            return File.Exists(path) ? File.GetLastWriteTimeUtc(path) : DateTime.MinValue;
        }
        catch
        {
            return DateTime.MinValue;
        }
    }

    public static NetworkGranularPreferences Read(string path)
    {
        bool allowPubChem = true;
        bool allowMolstar = true;
        bool allowUpdates = true;

        try
        {
            var json = File.ReadAllText(path, Encoding.UTF8);
            var dict = JsonHelper.Deserialize<Dictionary<string, object>>(json);
            if (dict != null)
            {
                if (JsonHelper.TryGetBoolIgnoreCase(dict, "allowPubChemLookup", out var pubchemVal))
                    allowPubChem = pubchemVal;
                if (JsonHelper.TryGetBoolIgnoreCase(dict, "allowMolstarRemoteFetch", out var molstarVal))
                    allowMolstar = molstarVal;
                if (JsonHelper.TryGetBoolIgnoreCase(dict, "allowUpdateCheck", out var updateVal))
                    allowUpdates = updateVal;
            }
        }
        catch { }

        return new NetworkGranularPreferences(allowPubChem, allowMolstar, allowUpdates);
    }

    public static DateTime? SaveAtomic(string path, NetworkGranularPreferences prefs)
    {
        var payload = new Dictionary<string, object>
        {
            ["allowPubChemLookup"] = prefs.AllowPubChemLookup,
            ["allowMolstarRemoteFetch"] = prefs.AllowMolstarRemoteFetch,
            ["allowUpdateCheck"] = prefs.AllowUpdateCheck
        };
        var json = JsonHelper.Serialize(payload);
        return AtomicFileStore.WriteTextAtomic(path, json, SettingsMutexName);
    }

    public static FileSystemWatcher? TryCreateWatcher(string path, Action onChangedDebounced, out Timer? debounceTimer)
    {
        debounceTimer = null;
        Timer? createdTimer = null;
        try
        {
            var dir = Path.GetDirectoryName(path);
            var fileName = Path.GetFileName(path);
            if (string.IsNullOrWhiteSpace(dir) || string.IsNullOrWhiteSpace(fileName))
                return null;

            Directory.CreateDirectory(dir!);
            createdTimer = new Timer(_ => onChangedDebounced(), null, Timeout.Infinite, Timeout.Infinite);
            var timer = createdTimer;

            var fsw = new FileSystemWatcher(dir!, fileName!)
            {
                NotifyFilter = NotifyFilters.LastWrite | NotifyFilters.CreationTime | NotifyFilters.FileName | NotifyFilters.Size,
                IncludeSubdirectories = false,
                EnableRaisingEvents = false
            };
            FileSystemEventHandler onFsEvent = (_, _) =>
            {
                try { timer.Change(120, Timeout.Infinite); } catch { }
            };
            RenamedEventHandler onRenamed = (_, _) =>
            {
                try { timer.Change(120, Timeout.Infinite); } catch { }
            };
            fsw.Changed += onFsEvent;
            fsw.Created += onFsEvent;
            fsw.Deleted += onFsEvent;
            fsw.Renamed += onRenamed;
            fsw.EnableRaisingEvents = true;
            debounceTimer = createdTimer;
            return fsw;
        }
        catch
        {
            try { createdTimer?.Dispose(); } catch { }
            debounceTimer = null;
            return null;
        }
    }
}
