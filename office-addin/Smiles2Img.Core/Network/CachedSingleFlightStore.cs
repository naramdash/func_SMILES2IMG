using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Smiles2Img.Common;

namespace Smiles2Img.Network;

/// <summary>
/// Thread-safe bounded LRU cache + negative-TTL cache + single-flight async deduplicator
/// with optional cross-process atomic JSON disk persistence.
/// Eliminates full-cache cliff clears, single-flight eviction races, and clear/flush races.
/// </summary>
internal sealed class CachedSingleFlightStore<TValue>
{
    public static readonly long DefaultEntryTtlTicks = TimeSpan.FromDays(30).Ticks;
    private static readonly long NegativeCacheTtlTicks = TimeSpan.FromSeconds(60).Ticks;
    private static readonly long TransientNegativeCacheTtlTicks = TimeSpan.FromSeconds(5).Ticks;

    private readonly LruCache<string, (TValue Value, long SavedUtcTicks)> _positiveCache;
    private readonly LruCache<string, long> _negativeCache;
    private readonly ConcurrentDictionary<string, Lazy<Task<TValue>>> _inFlight;
    private readonly StringComparer _comparer;
    private readonly int _maxEntries;
    private readonly string? _diskFileName;
    private readonly string? _diskMutexName;
    private readonly Func<TValue, long, string[]>? _serializeEntry;
    private readonly Func<string[], (bool Valid, TValue Value, long SavedUtcTicks)>? _deserializeEntry;
    private readonly Action? _scheduleDiskFlush;
    private readonly object _fileLock;

    private volatile bool _diskLoaded;
    private volatile bool _dirty;

    public string? DiskFileName => _diskFileName;

    public CachedSingleFlightStore(
        int maxEntries,
        int negativeLimit,
        StringComparer comparer,
        object? sharedFileLock = null,
        string? diskFileName = null,
        string? diskMutexName = null,
        Func<TValue, long, string[]>? serializeEntry = null,
        Func<string[], (bool Valid, TValue Value, long SavedUtcTicks)>? deserializeEntry = null,
        Action? scheduleDiskFlush = null)
    {
        _maxEntries = maxEntries;
        _comparer = comparer;
        _positiveCache = new LruCache<string, (TValue, long)>(maxEntries, comparer, threadSafe: true);
        _negativeCache = new LruCache<string, long>(negativeLimit, comparer, threadSafe: true);
        _inFlight = new ConcurrentDictionary<string, Lazy<Task<TValue>>>(comparer);
        _fileLock = sharedFileLock ?? new object();
        _diskFileName = diskFileName;
        _diskMutexName = diskMutexName;
        _serializeEntry = serializeEntry;
        _deserializeEntry = deserializeEntry;
        _scheduleDiskFlush = scheduleDiskFlush;
    }

    public static bool IsExpired(long savedUtcTicks)
        => DateTime.UtcNow.Ticks - savedUtcTicks > DefaultEntryTtlTicks;

    public bool TryGetCached(string key, out TValue value)
    {
        EnsureDiskLoaded();
        if (_positiveCache.TryGet(key, out var entry))
        {
            if (!IsExpired(entry.SavedUtcTicks))
            {
                value = entry.Value;
                return true;
            }
            _positiveCache.Remove(key);
        }
        value = default!;
        return false;
    }

    public void Put(string key, TValue value)
    {
        _positiveCache.Set(key, (value, DateTime.UtcNow.Ticks));
        _negativeCache.Remove(key);
        if (_diskFileName != null)
        {
            _dirty = true;
            _scheduleDiskFlush?.Invoke();
        }
    }

    public bool IsNegativelyCached(string key)
    {
        if (_negativeCache.TryGet(key, out var expiresAtTicks))
        {
            if (DateTime.UtcNow.Ticks < expiresAtTicks)
                return true;
            _negativeCache.Remove(key);
        }
        return false;
    }

    public void RecordNegative(string key, bool isTransient = false)
    {
        long ttl = isTransient ? TransientNegativeCacheTtlTicks : NegativeCacheTtlTicks;
        _negativeCache.Set(key, DateTime.UtcNow.Ticks + ttl);
    }

    public void ClearNegative() => _negativeCache.Clear();

    public void ClearMemoryOnly()
    {
        lock (_fileLock)
        {
            _positiveCache.Clear();
            _negativeCache.Clear();
            _dirty = false;
        }
    }

    /// <summary>
    /// Deduplicates concurrent lookups for identical keys using exact-entry removal so a newer
    /// in-flight request can never be evicted by an older completing caller.
    /// </summary>
    public TValue GetOrFetchSingleFlight(string key, Func<string, Task<TValue>> fetchAsync)
    {
        var lazy = _inFlight.GetOrAdd(key, k => new Lazy<Task<TValue>>(
            () => fetchAsync(k),
            LazyThreadSafetyMode.ExecutionAndPublication));
        try
        {
            return lazy.Value.GetAwaiter().GetResult();
        }
        finally
        {
            ((ICollection<KeyValuePair<string, Lazy<Task<TValue>>>>)_inFlight)
                .Remove(new KeyValuePair<string, Lazy<Task<TValue>>>(key, lazy));
        }
    }

    public void FlushIfDirty(Func<string, bool, string> getCacheFilePath)
    {
        if (_diskFileName == null || _diskMutexName == null || _serializeEntry == null)
            return;

        lock (_fileLock)
        {
            if (!_dirty) return;
            _dirty = false;

            var snapshot = _positiveCache.Snapshot(_maxEntries);
            var path = getCacheFilePath(_diskFileName, true);

            AtomicFileStore.MergeAndWriteJsonAtomic(path, _diskMutexName, existingDisk =>
            {
                var merged = new Dictionary<string, string[]>(Math.Min(_maxEntries, snapshot.Count + (existingDisk?.Count ?? 0)), _comparer);

                // Keep fresh entries written by other Office processes first, then overlay our own freshest entries.
                if (existingDisk != null && _deserializeEntry != null)
                {
                    foreach (var kvp in existingDisk)
                    {
                        if (merged.Count >= _maxEntries) break;
                        if (kvp.Value == null) continue;
                        var parsed = _deserializeEntry(kvp.Value);
                        if (parsed.Valid && !IsExpired(parsed.SavedUtcTicks))
                            merged[kvp.Key] = kvp.Value;
                    }
                }

                foreach (var kvp in snapshot)
                {
                    if (!IsExpired(kvp.Value.SavedUtcTicks))
                    {
                        if (!merged.ContainsKey(kvp.Key) && merged.Count >= _maxEntries)
                            continue;
                        merged[kvp.Key] = _serializeEntry(kvp.Value.Value, kvp.Value.SavedUtcTicks);
                    }
                }

                return merged;
            });
        }
    }

    private void EnsureDiskLoaded()
    {
        if (_diskFileName == null || _deserializeEntry == null || _diskLoaded)
            return;

        lock (_fileLock)
        {
            if (_diskLoaded) return;
            try
            {
                var path = GetDefaultCachePath(_diskFileName);
                if (File.Exists(path))
                {
                    var json = File.ReadAllText(path, Encoding.UTF8);
                    var dict = JsonHelper.Deserialize<Dictionary<string, string[]>>(json);
                    if (dict != null)
                    {
                        foreach (var kvp in dict)
                        {
                            if (kvp.Value == null) continue;
                            var parsed = _deserializeEntry(kvp.Value);
                            if (parsed.Valid && !IsExpired(parsed.SavedUtcTicks))
                                _positiveCache.Set(kvp.Key, (parsed.Value, parsed.SavedUtcTicks));
                        }
                    }
                }
            }
            catch { }
            finally
            {
                _diskLoaded = true;
            }
        }
    }

    private static string GetDefaultCachePath(string fileName)
        => Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "Smiles2Img",
            fileName);

    public static (bool Valid, string Value, long SavedUtcTicks) ParseSingleStringEntry(string[] raw)
    {
        if (raw.Length >= 2 &&
            !string.IsNullOrWhiteSpace(raw[0]) &&
            long.TryParse(raw[1], NumberStyles.Integer, CultureInfo.InvariantCulture, out var ticks))
        {
            return (true, raw[0], ticks);
        }
        return (false, "", 0);
    }

    public static string[] SerializeSingleStringEntry(string value, long ticks)
        => [value, ticks.ToString(CultureInfo.InvariantCulture)];
}
