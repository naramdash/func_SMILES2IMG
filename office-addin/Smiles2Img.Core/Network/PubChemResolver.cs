using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;

namespace Smiles2Img.Network;

/// <summary>
/// Queries the PubChem PUG REST API to resolve compound names, IUPAC names, Name/CAS-to-SMILES,
/// SMILES/Name-to-CAS, and CAS-to-Name, layered over <see cref="OfflineCompoundCatalog"/> with
/// 4 req/s rate limiting, single-flight HTTP deduplication, and debounced atomic persistent 30-day disk caching.
/// </summary>
public static class PubChemResolver
{
    private const int NegativeCacheLimit = 2048;
    private const int DiskCacheEntryLimit = 10000;
    private const int DiskFlushDebounceMs = 1500;
    private const string SmilesCacheFileName = "pubchem_cache_v2.json";
    private const string NameCacheFileName = "pubchem_name2smiles_cache_v2.json";
    private const string SmilesToCasCacheFileName = "pubchem_smiles2cas_cache_v1.json";
    private const string CasToNameCacheFileName = "pubchem_cas2name_cache_v1.json";
    private const string NameToCasCacheFileName = "pubchem_name2cas_cache_v1.json";
    private const string DiskMutexName = @"Local\func_SMILES2IMG_PubChemCacheMutex";

    private static readonly Regex PrefixedCasPattern = new(@"^CAS[-:\s]+([1-9]\d{1,6}-\d{2}-\d)$", RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly long NegativeCacheTtlTicks = TimeSpan.FromSeconds(60).Ticks;
    private static readonly long TransientNegativeCacheTtlTicks = TimeSpan.FromSeconds(5).Ticks;
    private static readonly long DiskCacheTtlTicks = TimeSpan.FromDays(30).Ticks;

    // PubChem PUG REST enforces a 5 req/s quota; cap outbound requests at 4 req/s per process.
    private const int PubChemMaxRequestsPerWindow = 4;
    private static readonly SemaphoreSlim PubChemRateGate = new(1, 1);
    private static readonly Queue<long> PubChemRequestTimestampsMs = new(PubChemMaxRequestsPerWindow + 1);
    private static readonly System.Diagnostics.Stopwatch MonotonicClock = System.Diagnostics.Stopwatch.StartNew();

    // Test hooks for deterministic offline/rate-limit/backoff verification (internal only).
    internal static Func<HttpRequestMessage, CancellationToken, Task<HttpResponseMessage>>? HttpSendOverride { get; set; }
    internal static int RateLimitWindowMs { get; set; } = 1000;
    internal static int RetryBaseDelayMs { get; set; } = 350;

    private static readonly ConcurrentDictionary<string, (string CompoundName, string IupacName, long SavedUtcTicks)> SmilesCache = new(StringComparer.Ordinal);
    private static readonly ConcurrentDictionary<string, long> FailedSmilesLookupUtcTicks = new(StringComparer.Ordinal);
    private static readonly ConcurrentDictionary<string, (string Smiles, long SavedUtcTicks)> NameToSmilesCache = new(StringComparer.OrdinalIgnoreCase);
    private static readonly ConcurrentDictionary<string, long> FailedNameLookupUtcTicks = new(StringComparer.OrdinalIgnoreCase);
    private static readonly ConcurrentDictionary<string, (string Cas, long SavedUtcTicks)> SmilesToCasCache = new(StringComparer.Ordinal);
    private static readonly ConcurrentDictionary<string, long> FailedSmilesToCasUtcTicks = new(StringComparer.Ordinal);
    private static readonly ConcurrentDictionary<string, (string Name, long SavedUtcTicks)> CasToNameCache = new(StringComparer.OrdinalIgnoreCase);
    private static readonly ConcurrentDictionary<string, long> FailedCasToNameUtcTicks = new(StringComparer.OrdinalIgnoreCase);
    private static readonly ConcurrentDictionary<string, (string Cas, long SavedUtcTicks)> NameToCasCache = new(StringComparer.OrdinalIgnoreCase);
    private static readonly ConcurrentDictionary<string, long> FailedNameToCasUtcTicks = new(StringComparer.OrdinalIgnoreCase);

    // Single-flight deduplication prevents duplicate concurrent HTTP requests for identical keys.
    private static readonly ConcurrentDictionary<string, Lazy<Task<(string CompoundName, string IupacName)>>> InFlightSmiles = new(StringComparer.Ordinal);
    private static readonly ConcurrentDictionary<string, Lazy<Task<string?>>> InFlightNames = new(StringComparer.OrdinalIgnoreCase);
    private static readonly ConcurrentDictionary<string, Lazy<Task<string?>>> InFlightSmilesToCas = new(StringComparer.Ordinal);
    private static readonly ConcurrentDictionary<string, Lazy<Task<string?>>> InFlightCasToName = new(StringComparer.OrdinalIgnoreCase);
    private static readonly ConcurrentDictionary<string, Lazy<Task<string?>>> InFlightNameToCas = new(StringComparer.OrdinalIgnoreCase);

    [ThreadStatic]
    private static JavaScriptSerializer? _threadSerializer;
    private static JavaScriptSerializer Serializer => _threadSerializer ??= new JavaScriptSerializer { MaxJsonLength = int.MaxValue };

    private static readonly HttpClient SharedHttpClient;
    private static readonly object FileLock = new();
    private static readonly Timer FlushTimer;
    private static volatile bool _cacheLoaded;
    private static bool _nameCacheLoaded;
    private static bool _smilesToCasCacheLoaded;
    private static bool _casToNameCacheLoaded;
    private static bool _nameToCasCacheLoaded;
    private static volatile bool _smilesCacheDirty;
    private static volatile bool _nameCacheDirty;
    private static volatile bool _smilesToCasCacheDirty;
    private static volatile bool _casToNameCacheDirty;
    private static volatile bool _nameToCasCacheDirty;

    static PubChemResolver()
    {
        try
        {
            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
            if (ServicePointManager.DefaultConnectionLimit < 16)
                ServicePointManager.DefaultConnectionLimit = 16;
        }
        catch { }

        SharedHttpClient = new HttpClient
        {
            Timeout = TimeSpan.FromSeconds(10)
        };
        try { SharedHttpClient.DefaultRequestHeaders.UserAgent.ParseAdd("func_SMILES2IMG/2.0"); } catch { }

        FlushTimer = new Timer(_ => FlushDirtyCaches(), null, Timeout.Infinite, Timeout.Infinite);
        AppDomain.CurrentDomain.ProcessExit += (_, _) => FlushDirtyCaches();
    }

    internal static IEnumerable<string> BuiltInNameOrCasKeys => OfflineCompoundCatalog.NameOrCasKeys;
    internal static IEnumerable<string> BuiltInSmilesKeys => OfflineCompoundCatalog.SmilesKeys;
    internal static IEnumerable<string> BuiltInCasKeys => OfflineCompoundCatalog.CasKeys;

    public static bool IsValidCasNumber(string? input) => OfflineCompoundCatalog.IsValidCasNumber(input);
    internal static bool IsNumericTriplet(string? input) => OfflineCompoundCatalog.IsNumericTriplet(input);

    internal static bool IsNegativelyCached(ConcurrentDictionary<string, long> cache, string key)
    {
        if (cache.TryGetValue(key, out var expiresAtUtcTicks))
        {
            if (DateTime.UtcNow.Ticks < expiresAtUtcTicks)
                return true;
            cache.TryRemove(key, out _);
        }
        return false;
    }

    internal static void RecordNegativeCache(ConcurrentDictionary<string, long> cache, string key, bool isTransient = false)
    {
        if (cache.Count >= NegativeCacheLimit)
            cache.Clear();
        long ttl = isTransient ? TransientNegativeCacheTtlTicks : NegativeCacheTtlTicks;
        cache[key] = DateTime.UtcNow.Ticks + ttl;
    }

    /// <summary>
    /// Clears all short-term negative lookup caches (called immediately when Online Lookup transitions OFF -> ON).
    /// </summary>
    public static void ClearNegativeCaches()
    {
        FailedSmilesLookupUtcTicks.Clear();
        FailedNameLookupUtcTicks.Clear();
        FailedSmilesToCasUtcTicks.Clear();
        FailedCasToNameUtcTicks.Clear();
        FailedNameToCasUtcTicks.Clear();
        RcsbPdbClient.ClearNegativeCache();
    }

    /// <summary>
    /// Clears all in-memory and persistent local PubChem/PDB disk caches (does not affect the built-in 115-compound catalog).
    /// </summary>
    public static void ClearLocalDiskCache()
    {
        SmilesCache.Clear();
        NameToSmilesCache.Clear();
        SmilesToCasCache.Clear();
        CasToNameCache.Clear();
        NameToCasCache.Clear();
        RcsbPdbClient.ClearCache();
        ClearNegativeCaches();
        _smilesCacheDirty = false;
        _nameCacheDirty = false;
        _smilesToCasCacheDirty = false;
        _casToNameCacheDirty = false;
        _nameToCasCacheDirty = false;

        try
        {
            lock (FileLock)
            {
                using var mutex = new Mutex(false, DiskMutexName);
                bool acquired = false;
                try
                {
                    try { acquired = mutex.WaitOne(1500); }
                    catch (AbandonedMutexException) { acquired = true; }

                    foreach (var fileName in new[] { SmilesCacheFileName, NameCacheFileName, SmilesToCasCacheFileName, CasToNameCacheFileName, NameToCasCacheFileName })
                    {
                        var path = GetCacheFilePath(fileName, ensureDir: false);
                        try { if (File.Exists(path)) File.Delete(path); } catch { }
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
        }
        catch { }
    }

    internal static void ResetRateLimiterForTest()
    {
        PubChemRateGate.Wait();
        try { PubChemRequestTimestampsMs.Clear(); }
        finally { PubChemRateGate.Release(); }
    }

    private static async Task WaitForPubChemRateSlotAsync(CancellationToken ct)
    {
        await PubChemRateGate.WaitAsync(ct).ConfigureAwait(false);
        try
        {
            int windowMs = Math.Max(0, RateLimitWindowMs);
            if (windowMs <= 0) return;

            while (true)
            {
                long nowMs = MonotonicClock.ElapsedMilliseconds;
                while (PubChemRequestTimestampsMs.Count > 0 && nowMs - PubChemRequestTimestampsMs.Peek() >= windowMs)
                    PubChemRequestTimestampsMs.Dequeue();

                if (PubChemRequestTimestampsMs.Count < PubChemMaxRequestsPerWindow)
                {
                    PubChemRequestTimestampsMs.Enqueue(nowMs);
                    return;
                }

                long oldestMs = PubChemRequestTimestampsMs.Peek();
                int delayMs = (int)Math.Max(15, windowMs - (nowMs - oldestMs) + 5);
                await Task.Delay(delayMs, ct).ConfigureAwait(false);
            }
        }
        finally
        {
            PubChemRateGate.Release();
        }
    }

    private static Task<HttpResponseMessage> SendPubChemWithRateLimitAndRetryAsync(
        Func<HttpRequestMessage> requestFactory,
        CancellationToken ct)
        => SendHttpWithRetryAsync(requestFactory, ct, WaitForPubChemRateSlotAsync);

    internal static async Task<HttpResponseMessage> SendHttpWithRetryAsync(
        Func<HttpRequestMessage> requestFactory,
        CancellationToken ct,
        Func<CancellationToken, Task>? beforeSendAsync = null)
    {
        const int maxRetries = 2;
        for (int attempt = 0; ; attempt++)
        {
            if (beforeSendAsync != null)
                await beforeSendAsync(ct).ConfigureAwait(false);

            using var req = requestFactory();
            var send = HttpSendOverride;
            var resp = send != null
                ? await send(req, ct).ConfigureAwait(false)
                : await SharedHttpClient.SendAsync(req, ct).ConfigureAwait(false);

            int status = (int)resp.StatusCode;
            bool isRetryable = status == 503 || status == 429;
            if (!isRetryable || attempt >= maxRetries)
                return resp;

            int delayMs = ComputeRetryDelayMs(resp, attempt);
            resp.Dispose();
            if (delayMs > 0)
                await Task.Delay(delayMs, ct).ConfigureAwait(false);
        }
    }

    private static int ComputeRetryDelayMs(HttpResponseMessage resp, int attempt)
    {
        try
        {
            var retryAfter = resp.Headers?.RetryAfter;
            if (retryAfter?.Delta != null)
            {
                int secMs = (int)retryAfter.Delta.Value.TotalMilliseconds;
                if (secMs > 0)
                    return Math.Min(2500, Math.Max(50, secMs));
            }
        }
        catch { }

        int baseMs = Math.Max(0, RetryBaseDelayMs);
        if (baseMs == 0) return 0;
        return Math.Min(2500, baseMs * (1 << attempt));
    }

    internal static bool IsTransientStatus(HttpStatusCode statusCode)
    {
        int code = (int)statusCode;
        return code == 429 || code == 503 || code == 502 || code == 504 || code == 500;
    }

    internal static bool IsCacheExpired(long savedUtcTicks)
        => DateTime.UtcNow.Ticks - savedUtcTicks > DiskCacheTtlTicks;

    private static string GetCacheFilePath(string fileName, bool ensureDir = false)
    {
        var dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Smiles2Img");
        if (ensureDir)
        {
            try { Directory.CreateDirectory(dir); } catch { }
        }
        return Path.Combine(dir, fileName);
    }

    private static void ScheduleDiskFlush()
    {
        try { FlushTimer.Change(DiskFlushDebounceMs, Timeout.Infinite); } catch { }
    }

    internal static void FlushDirtyCaches()
    {
        try { FlushTimer.Change(Timeout.Infinite, Timeout.Infinite); } catch { }

        if (_smilesCacheDirty)
        {
            _smilesCacheDirty = false;
            SaveDiskCacheAtomic(SmilesCacheFileName, () =>
            {
                var dict = new Dictionary<string, string[]>(Math.Min(SmilesCache.Count, DiskCacheEntryLimit));
                foreach (var kvp in SmilesCache)
                {
                    if (dict.Count >= DiskCacheEntryLimit) break;
                    if (!IsCacheExpired(kvp.Value.SavedUtcTicks))
                    {
                        dict[kvp.Key] =
                        [
                            kvp.Value.CompoundName,
                            kvp.Value.IupacName,
                            kvp.Value.SavedUtcTicks.ToString(CultureInfo.InvariantCulture)
                        ];
                    }
                }
                return dict;
            });
        }

        if (_nameCacheDirty)
        {
            _nameCacheDirty = false;
            FlushSingleStringCache(NameCacheFileName, NameToSmilesCache);
        }

        if (_smilesToCasCacheDirty)
        {
            _smilesToCasCacheDirty = false;
            FlushSingleStringCache(SmilesToCasCacheFileName, SmilesToCasCache);
        }

        if (_casToNameCacheDirty)
        {
            _casToNameCacheDirty = false;
            FlushSingleStringCache(CasToNameCacheFileName, CasToNameCache);
        }

        if (_nameToCasCacheDirty)
        {
            _nameToCasCacheDirty = false;
            FlushSingleStringCache(NameToCasCacheFileName, NameToCasCache);
        }
    }

    private static void FlushSingleStringCache(string fileName, ConcurrentDictionary<string, (string Value, long SavedUtcTicks)> cache)
    {
        SaveDiskCacheAtomic(fileName, () =>
        {
            var dict = new Dictionary<string, string[]>(Math.Min(cache.Count, DiskCacheEntryLimit));
            foreach (var kvp in cache)
            {
                if (dict.Count >= DiskCacheEntryLimit) break;
                if (!IsCacheExpired(kvp.Value.SavedUtcTicks))
                {
                    dict[kvp.Key] =
                    [
                        kvp.Value.Value,
                        kvp.Value.SavedUtcTicks.ToString(CultureInfo.InvariantCulture)
                    ];
                }
            }
            return dict;
        });
    }

    private static Dictionary<string, string[]>? ReadDiskCache(string fileName)
    {
        try
        {
            var path = GetCacheFilePath(fileName, ensureDir: false);
            if (!File.Exists(path)) return null;
            var json = File.ReadAllText(path, Encoding.UTF8);
            return Serializer.Deserialize<Dictionary<string, string[]>>(json);
        }
        catch
        {
            return null;
        }
    }

    private static void SaveDiskCacheAtomic(string fileName, Func<Dictionary<string, string[]>> buildPayload)
    {
        try
        {
            lock (FileLock)
            {
                var path = GetCacheFilePath(fileName, ensureDir: true);
                var json = Serializer.Serialize(buildPayload());

                using var mutex = new Mutex(false, DiskMutexName);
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
        }
        catch { }
    }

    private static void EnsureCacheLoaded()
    {
        if (_cacheLoaded) return;
        lock (FileLock)
        {
            if (_cacheLoaded) return;
            try
            {
                var dict = ReadDiskCache(SmilesCacheFileName);
                if (dict != null)
                {
                    foreach (var kvp in dict)
                    {
                        if (kvp.Value != null &&
                            kvp.Value.Length >= 3 &&
                            long.TryParse(kvp.Value[2], NumberStyles.Integer, CultureInfo.InvariantCulture, out var savedTicks) &&
                            !IsCacheExpired(savedTicks))
                        {
                            SmilesCache[kvp.Key] = (kvp.Value[0] ?? "", kvp.Value[1] ?? "", savedTicks);
                        }
                    }
                }
            }
            catch { }
            finally
            {
                _cacheLoaded = true;
            }
        }
    }

    private static void EnsureNameCacheLoaded()
        => EnsureSingleStringCacheLoaded(NameCacheFileName, NameToSmilesCache, ref _nameCacheLoaded);

    private static void EnsureSmilesToCasCacheLoaded()
        => EnsureSingleStringCacheLoaded(SmilesToCasCacheFileName, SmilesToCasCache, ref _smilesToCasCacheLoaded);

    private static void EnsureCasToNameCacheLoaded()
        => EnsureSingleStringCacheLoaded(CasToNameCacheFileName, CasToNameCache, ref _casToNameCacheLoaded);

    private static void EnsureNameToCasCacheLoaded()
        => EnsureSingleStringCacheLoaded(NameToCasCacheFileName, NameToCasCache, ref _nameToCasCacheLoaded);

    private static void EnsureSingleStringCacheLoaded(
        string fileName,
        ConcurrentDictionary<string, (string Value, long SavedUtcTicks)> target,
        ref bool loadedFlag)
    {
        if (Volatile.Read(ref loadedFlag)) return;
        lock (FileLock)
        {
            if (Volatile.Read(ref loadedFlag)) return;
            try
            {
                var dict = ReadDiskCache(fileName);
                if (dict != null)
                {
                    foreach (var kvp in dict)
                    {
                        if (kvp.Value != null &&
                            kvp.Value.Length >= 2 &&
                            !string.IsNullOrWhiteSpace(kvp.Value[0]) &&
                            long.TryParse(kvp.Value[1], NumberStyles.Integer, CultureInfo.InvariantCulture, out var savedTicks) &&
                            !IsCacheExpired(savedTicks))
                        {
                            target[kvp.Key] = (kvp.Value[0], savedTicks);
                        }
                    }
                }
            }
            catch { }
            finally
            {
                Volatile.Write(ref loadedFlag, true);
            }
        }
    }

    /// <summary>
    /// Resolves compound title and IUPAC name from the built-in catalog and local disk cache only (zero network).
    /// </summary>
    public static (string CompoundName, string IupacName) ResolveCompoundOffline(string? smiles)
    {
        if (string.IsNullOrWhiteSpace(smiles)) return ("", "");
        var s = smiles!.Trim();

        if (OfflineCompoundCatalog.TryResolveSmiles(s, out var builtIn))
            return builtIn;

        EnsureCacheLoaded();
        if (SmilesCache.TryGetValue(s, out var cached))
        {
            if (!IsCacheExpired(cached.SavedUtcTicks))
                return (cached.CompoundName, cached.IupacName);
            SmilesCache.TryRemove(s, out _);
        }

        return ("", "");
    }

    /// <summary>
    /// Resolves compound title and IUPAC name from PubChem given a SMILES string.
    /// Always checks the built-in catalog and local disk cache first; external requests are gated
    /// by NetworkPolicyManager.CanUsePubChem (default OFF) and single-flight deduplicated.
    /// </summary>
    public static (string CompoundName, string IupacName) ResolveCompound(string? smiles, int timeoutMs = 2500, string? documentKey = null)
    {
        if (string.IsNullOrWhiteSpace(smiles)) return ("", "");
        var s = smiles!.Trim();

        var offline = ResolveCompoundOffline(s);
        if (!string.IsNullOrEmpty(offline.CompoundName) || !string.IsNullOrEmpty(offline.IupacName))
            return offline;

        // Offline policy: never transmit SMILES externally and do not pollute negative cache.
        if (!NetworkPolicyManager.CanUsePubChemForDocument(documentKey))
            return ("", "");

        if (IsNegativelyCached(FailedSmilesLookupUtcTicks, s))
            return ("", "");

        var lazy = InFlightSmiles.GetOrAdd(s, key => new Lazy<Task<(string, string)>>(
            () => FetchCompoundFromPubChemAsync(key, timeoutMs),
            LazyThreadSafetyMode.ExecutionAndPublication));

        try
        {
            return lazy.Value.GetAwaiter().GetResult();
        }
        finally
        {
            InFlightSmiles.TryRemove(s, out _);
        }
    }

    private static async Task<(string CompoundName, string IupacName)> FetchCompoundFromPubChemAsync(string smiles, int timeoutMs)
    {
        bool transientFailure = false;
        try
        {
            using var cts = new CancellationTokenSource(Math.Max(timeoutMs, 4000));
            using var resp = await SendPubChemWithRateLimitAndRetryAsync(
                () => new HttpRequestMessage(HttpMethod.Post, "https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/smiles/property/Title,IUPACName/JSON")
                {
                    Content = new StringContent("smiles=" + Uri.EscapeDataString(smiles), Encoding.UTF8, "application/x-www-form-urlencoded")
                },
                cts.Token).ConfigureAwait(false);

            if (!resp.IsSuccessStatusCode)
            {
                RecordNegativeCache(FailedSmilesLookupUtcTicks, smiles, isTransient: IsTransientStatus(resp.StatusCode));
                return ("", "");
            }

            var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            var data = Serializer.Deserialize<Dictionary<string, object>>(json);
            if (data != null && data.TryGetValue("PropertyTable", out var propTableObj) && propTableObj is Dictionary<string, object> propTable &&
                propTable.TryGetValue("Properties", out var propsObj) && propsObj is System.Collections.ArrayList props && props.Count > 0 &&
                props[0] is Dictionary<string, object> firstProp)
            {
                var title = firstProp.TryGetValue("Title", out var t) && t != null ? t.ToString()!.Trim() : "";
                var iupac = firstProp.TryGetValue("IUPACName", out var u) && u != null ? u.ToString()!.Trim() : "";

                if (!string.IsNullOrEmpty(title) || !string.IsNullOrEmpty(iupac))
                {
                    if (SmilesCache.Count >= DiskCacheEntryLimit) SmilesCache.Clear();
                    SmilesCache[smiles] = (title, iupac, DateTime.UtcNow.Ticks);
                    FailedSmilesLookupUtcTicks.TryRemove(smiles, out _);
                    _smilesCacheDirty = true;
                    ScheduleDiskFlush();
                    return (title, iupac);
                }
            }
        }
        catch
        {
            transientFailure = true;
        }

        RecordNegativeCache(FailedSmilesLookupUtcTicks, smiles, isTransient: transientFailure);
        return ("", "");
    }

    /// <summary>
    /// Resolves a chemical name, IUPAC name, or CAS registry number using only the built-in
    /// offline catalog and local persistent disk cache without performing any network calls.
    /// </summary>
    public static string? ResolveNameToSmilesOffline(string? nameOrCas)
    {
        if (string.IsNullOrWhiteSpace(nameOrCas)) return null;
        var q = nameOrCas!.Trim();
        if (OfflineCompoundCatalog.IsNumericTriplet(q) && !OfflineCompoundCatalog.IsValidCasNumber(q))
            return null;

        if (OfflineCompoundCatalog.TryResolveNameOrCas(q, out var builtInSmiles))
            return builtInSmiles;

        EnsureNameCacheLoaded();
        if (NameToSmilesCache.TryGetValue(q, out var cached))
        {
            if (!IsCacheExpired(cached.SavedUtcTicks))
                return cached.Smiles;
            NameToSmilesCache.TryRemove(q, out _);
        }

        return null;
    }

    /// <summary>
    /// Resolves a chemical name, IUPAC name, or CAS registry number to a canonical SMILES string.
    /// Checks the built-in catalog first, then persistent local cache, then PubChem REST API
    /// (gated by NetworkPolicyManager.CanUsePubChem, rate-limited to 4 req/s, single-flight).
    /// </summary>
    public static string? ResolveNameToSmiles(string? nameOrCas, int timeoutMs = 3000, string? documentKey = null)
    {
        if (string.IsNullOrWhiteSpace(nameOrCas)) return null;
        var q = nameOrCas!.Trim();

        var offline = ResolveNameToSmilesOffline(q);
        if (!string.IsNullOrEmpty(offline))
            return offline;

        if (OfflineCompoundCatalog.IsNumericTriplet(q) && !OfflineCompoundCatalog.IsValidCasNumber(q))
            return null;

        // Offline policy: never issue external request and never record negative cache.
        if (!NetworkPolicyManager.CanUsePubChemForDocument(documentKey))
            return null;

        if (IsNegativelyCached(FailedNameLookupUtcTicks, q))
            return null;

        var lazy = InFlightNames.GetOrAdd(q, key => new Lazy<Task<string?>>(
            () => FetchNameToSmilesFromPubChemAsync(key, timeoutMs),
            LazyThreadSafetyMode.ExecutionAndPublication));

        try
        {
            return lazy.Value.GetAwaiter().GetResult();
        }
        finally
        {
            InFlightNames.TryRemove(q, out _);
        }
    }

    private static async Task<string?> FetchNameToSmilesFromPubChemAsync(string query, int timeoutMs)
    {
        bool transientFailure = false;
        try
        {
            using var cts = new CancellationTokenSource(Math.Max(timeoutMs, 5000));
            var url = $"https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/name/{Uri.EscapeDataString(query)}/property/IsomericSMILES,CanonicalSMILES,ConnectivitySMILES/JSON";
            using var resp = await SendPubChemWithRateLimitAndRetryAsync(
                () => new HttpRequestMessage(HttpMethod.Get, url),
                cts.Token).ConfigureAwait(false);

            if (!resp.IsSuccessStatusCode)
            {
                RecordNegativeCache(FailedNameLookupUtcTicks, query, isTransient: IsTransientStatus(resp.StatusCode));
                return null;
            }

            var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            var data = Serializer.Deserialize<Dictionary<string, object>>(json);
            if (data != null && data.TryGetValue("PropertyTable", out var propTableObj) && propTableObj is Dictionary<string, object> propTable &&
                propTable.TryGetValue("Properties", out var propsObj) && propsObj is System.Collections.ArrayList props && props.Count > 0 &&
                props[0] is Dictionary<string, object> firstProp)
            {
                string[] keys = ["IsomericSMILES", "CanonicalSMILES", "ConnectivitySMILES", "SMILES"];
                foreach (var k in keys)
                {
                    if (firstProp.TryGetValue(k, out var val) && val != null && !string.IsNullOrWhiteSpace(val.ToString()))
                    {
                        var smiles = val.ToString()!.Trim();
                        if (NameToSmilesCache.Count >= DiskCacheEntryLimit) NameToSmilesCache.Clear();
                        NameToSmilesCache[query] = (smiles, DateTime.UtcNow.Ticks);
                        FailedNameLookupUtcTicks.TryRemove(query, out _);
                        _nameCacheDirty = true;
                        ScheduleDiskFlush();
                        return smiles;
                    }
                }
            }
        }
        catch
        {
            transientFailure = true;
        }

        RecordNegativeCache(FailedNameLookupUtcTicks, query, isTransient: transientFailure);
        return null;
    }

    /// <summary>
    /// Extracts the first valid CAS Registry Number (format + mathematical check digit) from a
    /// PubChem PUG REST <c>/synonyms/JSON</c> payload. Prefers bare CAS tokens and falls back to
    /// <c>CAS-XX-XX-X</c> prefixed tokens when no bare CAS synonym exists.
    /// </summary>
    internal static string? ExtractFirstValidCasFromSynonymsJson(string? json)
    {
        if (string.IsNullOrWhiteSpace(json)) return null;
        try
        {
            var data = Serializer.Deserialize<Dictionary<string, object>>(json!);
            if (data == null ||
                !data.TryGetValue("InformationList", out var listObj) ||
                listObj is not Dictionary<string, object> infoList ||
                !infoList.TryGetValue("Information", out var infoArrObj) ||
                infoArrObj is not System.Collections.ArrayList infoArr ||
                infoArr.Count == 0 ||
                infoArr[0] is not Dictionary<string, object> firstInfo ||
                !firstInfo.TryGetValue("Synonym", out var synObj) ||
                synObj is not System.Collections.ArrayList synonyms)
            {
                return null;
            }

            string? prefixedFallback = null;
            foreach (var item in synonyms)
            {
                if (item == null) continue;
                var candidate = item.ToString()!.Trim();
                if (string.IsNullOrEmpty(candidate)) continue;

                if (OfflineCompoundCatalog.IsValidCasNumber(candidate))
                    return candidate;

                if (prefixedFallback == null)
                {
                    var m = PrefixedCasPattern.Match(candidate);
                    if (m.Success && OfflineCompoundCatalog.IsValidCasNumber(m.Groups[1].Value))
                        prefixedFallback = m.Groups[1].Value;
                }
            }

            return prefixedFallback;
        }
        catch
        {
            return null;
        }
    }

    /// <summary>
    /// Resolves a strict CAS Registry Number to canonical SMILES from the built-in catalog and local disk cache only.
    /// </summary>
    public static string? ResolveCasToSmilesOffline(string? cas)
    {
        if (string.IsNullOrWhiteSpace(cas)) return null;
        var q = cas!.Trim();
        if (!OfflineCompoundCatalog.IsValidCasNumber(q)) return null;

        if (OfflineCompoundCatalog.TryResolveCasToSmiles(q, out var builtIn))
            return builtIn;

        EnsureNameCacheLoaded();
        if (NameToSmilesCache.TryGetValue(q, out var cached))
        {
            if (!IsCacheExpired(cached.SavedUtcTicks))
                return cached.Smiles;
            NameToSmilesCache.TryRemove(q, out _);
        }

        return null;
    }

    /// <summary>
    /// Resolves a strict CAS Registry Number to canonical SMILES (offline catalog -> 30d cache -> opt-in PubChem).
    /// </summary>
    public static string? ResolveCasToSmiles(string? cas, int timeoutMs = 3000, string? documentKey = null)
    {
        if (string.IsNullOrWhiteSpace(cas)) return null;
        var q = cas!.Trim();
        if (!OfflineCompoundCatalog.IsValidCasNumber(q)) return null;
        return ResolveNameToSmiles(q, timeoutMs, documentKey);
    }

    /// <summary>
    /// Resolves a SMILES string to its representative CAS Registry Number from the built-in catalog and 30-day cache only.
    /// </summary>
    public static string? ResolveSmilesToCasOffline(string? smiles)
    {
        if (string.IsNullOrWhiteSpace(smiles)) return null;
        var s = smiles!.Trim();

        if (OfflineCompoundCatalog.TryResolveSmilesToCas(s, out var builtIn))
            return builtIn;

        EnsureSmilesToCasCacheLoaded();
        if (SmilesToCasCache.TryGetValue(s, out var cached))
        {
            if (!IsCacheExpired(cached.SavedUtcTicks))
                return cached.Cas;
            SmilesToCasCache.TryRemove(s, out _);
        }

        return null;
    }

    /// <summary>
    /// Resolves a SMILES string to its representative CAS Registry Number (offline catalog -> 30d cache -> opt-in PubChem synonyms).
    /// </summary>
    public static string? ResolveSmilesToCas(string? smiles, int timeoutMs = 3000, string? documentKey = null)
    {
        if (string.IsNullOrWhiteSpace(smiles)) return null;
        var s = smiles!.Trim();

        var offline = ResolveSmilesToCasOffline(s);
        if (!string.IsNullOrEmpty(offline))
            return offline;

        if (!NetworkPolicyManager.CanUsePubChemForDocument(documentKey))
            return null;

        if (IsNegativelyCached(FailedSmilesToCasUtcTicks, s))
            return null;

        var lazy = InFlightSmilesToCas.GetOrAdd(s, key => new Lazy<Task<string?>>(
            () => FetchSmilesToCasFromPubChemAsync(key, timeoutMs),
            LazyThreadSafetyMode.ExecutionAndPublication));

        try
        {
            return lazy.Value.GetAwaiter().GetResult();
        }
        finally
        {
            InFlightSmilesToCas.TryRemove(s, out _);
        }
    }

    private static async Task<string?> FetchSmilesToCasFromPubChemAsync(string smiles, int timeoutMs)
    {
        bool transientFailure = false;
        try
        {
            using var cts = new CancellationTokenSource(Math.Max(timeoutMs, 5000));
            using var resp = await SendPubChemWithRateLimitAndRetryAsync(
                () => new HttpRequestMessage(HttpMethod.Post, "https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/smiles/synonyms/JSON")
                {
                    Content = new StringContent("smiles=" + Uri.EscapeDataString(smiles), Encoding.UTF8, "application/x-www-form-urlencoded")
                },
                cts.Token).ConfigureAwait(false);

            if (!resp.IsSuccessStatusCode)
            {
                RecordNegativeCache(FailedSmilesToCasUtcTicks, smiles, isTransient: IsTransientStatus(resp.StatusCode));
                return null;
            }

            var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            var cas = ExtractFirstValidCasFromSynonymsJson(json);
            if (!string.IsNullOrEmpty(cas))
            {
                if (SmilesToCasCache.Count >= DiskCacheEntryLimit) SmilesToCasCache.Clear();
                SmilesToCasCache[smiles] = (cas!, DateTime.UtcNow.Ticks);
                FailedSmilesToCasUtcTicks.TryRemove(smiles, out _);
                _smilesToCasCacheDirty = true;
                ScheduleDiskFlush();
                return cas;
            }
        }
        catch
        {
            transientFailure = true;
        }

        RecordNegativeCache(FailedSmilesToCasUtcTicks, smiles, isTransient: transientFailure);
        return null;
    }

    /// <summary>
    /// Resolves a strict CAS Registry Number to its substance name from the built-in catalog and 30-day cache only.
    /// </summary>
    public static string? ResolveCasToNameOffline(string? cas)
    {
        if (string.IsNullOrWhiteSpace(cas)) return null;
        var q = cas!.Trim();
        if (!OfflineCompoundCatalog.IsValidCasNumber(q)) return null;

        if (OfflineCompoundCatalog.TryResolveCasToCompound(q, out var builtIn))
        {
            var resolved = !string.IsNullOrWhiteSpace(builtIn.CompoundName) ? builtIn.CompoundName : builtIn.IupacName;
            if (!string.IsNullOrWhiteSpace(resolved))
                return resolved;
        }

        EnsureCasToNameCacheLoaded();
        if (CasToNameCache.TryGetValue(q, out var cached))
        {
            if (!IsCacheExpired(cached.SavedUtcTicks))
                return cached.Name;
            CasToNameCache.TryRemove(q, out _);
        }

        return null;
    }

    /// <summary>
    /// Resolves a strict CAS Registry Number directly to its substance name (offline catalog -> 30d cache -> opt-in PubChem).
    /// </summary>
    public static string? ResolveCasToName(string? cas, int timeoutMs = 3000, string? documentKey = null)
    {
        if (string.IsNullOrWhiteSpace(cas)) return null;
        var q = cas!.Trim();
        if (!OfflineCompoundCatalog.IsValidCasNumber(q)) return null;

        var offline = ResolveCasToNameOffline(q);
        if (!string.IsNullOrEmpty(offline))
            return offline;

        if (!NetworkPolicyManager.CanUsePubChemForDocument(documentKey))
            return null;

        if (IsNegativelyCached(FailedCasToNameUtcTicks, q))
            return null;

        var lazy = InFlightCasToName.GetOrAdd(q, key => new Lazy<Task<string?>>(
            () => FetchCasToNameFromPubChemAsync(key, timeoutMs),
            LazyThreadSafetyMode.ExecutionAndPublication));

        try
        {
            return lazy.Value.GetAwaiter().GetResult();
        }
        finally
        {
            InFlightCasToName.TryRemove(q, out _);
        }
    }

    private static async Task<string?> FetchCasToNameFromPubChemAsync(string cas, int timeoutMs)
    {
        bool transientFailure = false;
        try
        {
            using var cts = new CancellationTokenSource(Math.Max(timeoutMs, 5000));
            var url = $"https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/name/{Uri.EscapeDataString(cas)}/property/Title,IUPACName/JSON";
            using var resp = await SendPubChemWithRateLimitAndRetryAsync(
                () => new HttpRequestMessage(HttpMethod.Get, url),
                cts.Token).ConfigureAwait(false);

            if (!resp.IsSuccessStatusCode)
            {
                RecordNegativeCache(FailedCasToNameUtcTicks, cas, isTransient: IsTransientStatus(resp.StatusCode));
                return null;
            }

            var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            var data = Serializer.Deserialize<Dictionary<string, object>>(json);
            if (data != null && data.TryGetValue("PropertyTable", out var propTableObj) && propTableObj is Dictionary<string, object> propTable &&
                propTable.TryGetValue("Properties", out var propsObj) && propsObj is System.Collections.ArrayList props && props.Count > 0 &&
                props[0] is Dictionary<string, object> firstProp)
            {
                var title = firstProp.TryGetValue("Title", out var t) && t != null ? t.ToString()!.Trim() : "";
                var iupac = firstProp.TryGetValue("IUPACName", out var u) && u != null ? u.ToString()!.Trim() : "";
                var name = !string.IsNullOrWhiteSpace(title) ? title : iupac;
                if (!string.IsNullOrWhiteSpace(name))
                {
                    if (CasToNameCache.Count >= DiskCacheEntryLimit) CasToNameCache.Clear();
                    CasToNameCache[cas] = (name, DateTime.UtcNow.Ticks);
                    FailedCasToNameUtcTicks.TryRemove(cas, out _);
                    _casToNameCacheDirty = true;
                    ScheduleDiskFlush();
                    return name;
                }
            }
        }
        catch
        {
            transientFailure = true;
        }

        RecordNegativeCache(FailedCasToNameUtcTicks, cas, isTransient: transientFailure);
        return null;
    }

    /// <summary>
    /// Resolves a chemical name / IUPAC name / alias to its representative CAS Registry Number
    /// from the built-in catalog and 30-day local cache only.
    /// </summary>
    public static string? ResolveNameToCasOffline(string? name)
    {
        if (string.IsNullOrWhiteSpace(name)) return null;
        var q = name!.Trim();
        if (OfflineCompoundCatalog.IsNumericTriplet(q))
            return OfflineCompoundCatalog.IsValidCasNumber(q) ? q : null;

        if (OfflineCompoundCatalog.TryResolveNameToCas(q, out var builtIn))
            return builtIn;

        EnsureNameToCasCacheLoaded();
        if (NameToCasCache.TryGetValue(q, out var cached))
        {
            if (!IsCacheExpired(cached.SavedUtcTicks))
                return cached.Cas;
            NameToCasCache.TryRemove(q, out _);
        }

        return null;
    }

    /// <summary>
    /// Resolves a chemical name / IUPAC name / alias directly to its representative CAS Registry Number
    /// (offline catalog -> 30d cache -> opt-in PubChem synonyms).
    /// </summary>
    public static string? ResolveNameToCas(string? name, int timeoutMs = 3000, string? documentKey = null)
    {
        if (string.IsNullOrWhiteSpace(name)) return null;
        var q = name!.Trim();

        var offline = ResolveNameToCasOffline(q);
        if (!string.IsNullOrEmpty(offline))
            return offline;

        if (OfflineCompoundCatalog.IsNumericTriplet(q) && !OfflineCompoundCatalog.IsValidCasNumber(q))
            return null;

        if (!NetworkPolicyManager.CanUsePubChemForDocument(documentKey))
            return null;

        if (IsNegativelyCached(FailedNameToCasUtcTicks, q))
            return null;

        var lazy = InFlightNameToCas.GetOrAdd(q, key => new Lazy<Task<string?>>(
            () => FetchNameToCasFromPubChemAsync(key, timeoutMs),
            LazyThreadSafetyMode.ExecutionAndPublication));

        try
        {
            return lazy.Value.GetAwaiter().GetResult();
        }
        finally
        {
            InFlightNameToCas.TryRemove(q, out _);
        }
    }

    private static async Task<string?> FetchNameToCasFromPubChemAsync(string name, int timeoutMs)
    {
        bool transientFailure = false;
        try
        {
            using var cts = new CancellationTokenSource(Math.Max(timeoutMs, 5000));
            var url = $"https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/name/{Uri.EscapeDataString(name)}/synonyms/JSON";
            using var resp = await SendPubChemWithRateLimitAndRetryAsync(
                () => new HttpRequestMessage(HttpMethod.Get, url),
                cts.Token).ConfigureAwait(false);

            if (!resp.IsSuccessStatusCode)
            {
                RecordNegativeCache(FailedNameToCasUtcTicks, name, isTransient: IsTransientStatus(resp.StatusCode));
                return null;
            }

            var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            var cas = ExtractFirstValidCasFromSynonymsJson(json);
            if (!string.IsNullOrEmpty(cas))
            {
                if (NameToCasCache.Count >= DiskCacheEntryLimit) NameToCasCache.Clear();
                NameToCasCache[name] = (cas!, DateTime.UtcNow.Ticks);
                FailedNameToCasUtcTicks.TryRemove(name, out _);
                _nameToCasCacheDirty = true;
                ScheduleDiskFlush();
                return cas;
            }
        }
        catch
        {
            transientFailure = true;
        }

        RecordNegativeCache(FailedNameToCasUtcTicks, name, isTransient: transientFailure);
        return null;
    }
}
