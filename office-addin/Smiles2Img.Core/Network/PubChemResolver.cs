using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net.Http;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using Smiles2Img.Common;

namespace Smiles2Img.Network;

/// <summary>
/// Queries the PubChem PUG REST API to resolve compound names, IUPAC names, Name/CAS-to-SMILES,
/// SMILES/Name-to-CAS, and CAS-to-Name, layered over <see cref="OfflineCompoundCatalog"/> with
/// 4 req/s rate limiting, single-flight HTTP deduplication, LRU eviction, and cross-process atomic 30-day disk caching.
/// </summary>
public static class PubChemResolver
{
    private const int NegativeCacheLimit = 2048;
    private const int DiskCacheEntryLimit = 10000;
    private const int DiskFlushDebounceMs = 1500;
    private const string DiskMutexName = @"Local\func_SMILES2IMG_PubChemCacheMutex";

    private static readonly Regex PrefixedCasPattern = new(@"^CAS[-:\s]+([1-9]\d{1,6}-\d{2}-\d)$", RegexOptions.IgnoreCase | RegexOptions.Compiled);

    private static readonly object FileLock = new();
    private static readonly Timer FlushTimer;

    private static readonly CachedSingleFlightStore<(string CompoundName, string IupacName)> SmilesStore;
    private static readonly CachedSingleFlightStore<string> NameToSmilesStore;
    private static readonly CachedSingleFlightStore<string> SmilesToCasStore;
    private static readonly CachedSingleFlightStore<string> CasToNameStore;
    private static readonly CachedSingleFlightStore<string> NameToCasStore;

    // Test hooks forwarded to HttpRetryTransport for deterministic offline/rate-limit/backoff verification.
    internal static Func<HttpRequestMessage, CancellationToken, Task<HttpResponseMessage>>? HttpSendOverride
    {
        get => HttpRetryTransport.HttpSendOverride;
        set => HttpRetryTransport.HttpSendOverride = value;
    }

    internal static int RateLimitWindowMs
    {
        get => HttpRetryTransport.RateLimitWindowMs;
        set => HttpRetryTransport.RateLimitWindowMs = value;
    }

    internal static int RetryBaseDelayMs
    {
        get => HttpRetryTransport.RetryBaseDelayMs;
        set => HttpRetryTransport.RetryBaseDelayMs = value;
    }

    static PubChemResolver()
    {
        SmilesStore = new CachedSingleFlightStore<(string CompoundName, string IupacName)>(
            DiskCacheEntryLimit, NegativeCacheLimit, StringComparer.Ordinal, FileLock,
            diskFileName: "pubchem_cache_v2.json",
            diskMutexName: DiskMutexName,
            serializeEntry: (val, ticks) => [val.CompoundName, val.IupacName, ticks.ToString(CultureInfo.InvariantCulture)],
            deserializeEntry: raw =>
            {
                if (raw.Length >= 3 &&
                    long.TryParse(raw[2], NumberStyles.Integer, CultureInfo.InvariantCulture, out var ticks))
                {
                    return (true, (raw[0] ?? "", raw[1] ?? ""), ticks);
                }
                return (false, ("", ""), 0);
            },
            scheduleDiskFlush: ScheduleDiskFlush);

        NameToSmilesStore = CreateStringStore("pubchem_name2smiles_cache_v2.json", StringComparer.OrdinalIgnoreCase);
        SmilesToCasStore = CreateStringStore("pubchem_smiles2cas_cache_v1.json", StringComparer.Ordinal);
        CasToNameStore = CreateStringStore("pubchem_cas2name_cache_v1.json", StringComparer.OrdinalIgnoreCase);
        NameToCasStore = CreateStringStore("pubchem_name2cas_cache_v1.json", StringComparer.OrdinalIgnoreCase);

        FlushTimer = new Timer(_ => FlushDirtyCaches(), null, Timeout.Infinite, Timeout.Infinite);
        AppDomain.CurrentDomain.ProcessExit += (_, _) =>
        {
            // Run on a bounded worker so ProcessExit cannot hang if another process holds the disk mutex.
            try
            {
                var task = Task.Run(FlushDirtyCaches);
                task.Wait(600);
            }
            catch { }
        };
    }

    private static CachedSingleFlightStore<string> CreateStringStore(string fileName, StringComparer comparer)
        => new(
            DiskCacheEntryLimit, NegativeCacheLimit, comparer, FileLock,
            diskFileName: fileName,
            diskMutexName: DiskMutexName,
            serializeEntry: CachedSingleFlightStore<string>.SerializeSingleStringEntry,
            deserializeEntry: CachedSingleFlightStore<string>.ParseSingleStringEntry,
            scheduleDiskFlush: ScheduleDiskFlush);

    internal static IEnumerable<string> BuiltInNameOrCasKeys => OfflineCompoundCatalog.NameOrCasKeys;
    internal static IEnumerable<string> BuiltInSmilesKeys => OfflineCompoundCatalog.SmilesKeys;
    internal static IEnumerable<string> BuiltInCasKeys => OfflineCompoundCatalog.CasKeys;

    public static bool IsValidCasNumber(string? input) => OfflineCompoundCatalog.IsValidCasNumber(input);
    internal static bool IsNumericTriplet(string? input) => OfflineCompoundCatalog.IsNumericTriplet(input);

    internal static void ResetRateLimiterForTest() => HttpRetryTransport.ResetPubChemRateLimiterForTest();

    /// <summary>
    /// Clears all short-term negative lookup caches (called immediately when Online Lookup transitions OFF -> ON).
    /// </summary>
    public static void ClearNegativeCaches()
    {
        SmilesStore.ClearNegative();
        NameToSmilesStore.ClearNegative();
        SmilesToCasStore.ClearNegative();
        CasToNameStore.ClearNegative();
        NameToCasStore.ClearNegative();
        RcsbPdbClient.ClearNegativeCache();
    }

    /// <summary>
    /// Clears all in-memory and persistent local PubChem/PDB disk caches (does not affect the built-in catalog).
    /// </summary>
    public static void ClearLocalDiskCache()
    {
        try { FlushTimer.Change(Timeout.Infinite, Timeout.Infinite); } catch { }

        lock (FileLock)
        {
            SmilesStore.ClearMemoryOnly();
            NameToSmilesStore.ClearMemoryOnly();
            SmilesToCasStore.ClearMemoryOnly();
            CasToNameStore.ClearMemoryOnly();
            NameToCasStore.ClearMemoryOnly();
            RcsbPdbClient.ClearCache();

            var paths = new List<string>(5);
            foreach (var name in new[]
            {
                SmilesStore.DiskFileName,
                NameToSmilesStore.DiskFileName,
                SmilesToCasStore.DiskFileName,
                CasToNameStore.DiskFileName,
                NameToCasStore.DiskFileName
            })
            {
                if (!string.IsNullOrEmpty(name))
                    paths.Add(GetCacheFilePath(name!, ensureDir: false));
            }
            AtomicFileStore.DeleteFilesWithMutex(paths, DiskMutexName);
        }
    }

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
        SmilesStore.FlushIfDirty(GetCacheFilePath);
        NameToSmilesStore.FlushIfDirty(GetCacheFilePath);
        SmilesToCasStore.FlushIfDirty(GetCacheFilePath);
        CasToNameStore.FlushIfDirty(GetCacheFilePath);
        NameToCasStore.FlushIfDirty(GetCacheFilePath);
    }

    private static Dictionary<string, object>? TryExtractFirstPropertyRow(string json)
    {
        var data = JsonHelper.Deserialize<Dictionary<string, object>>(json);
        if (JsonHelper.TryGetDict(data, "PropertyTable", out var propTable) &&
            JsonHelper.TryGetList(propTable, "Properties", out var props) &&
            props != null && props.Count > 0 &&
            props[0] is Dictionary<string, object> firstProp)
        {
            return firstProp;
        }
        return null;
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

        return SmilesStore.TryGetCached(s, out var cached) ? cached : ("", "");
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

        if (!NetworkPolicyManager.CanUsePubChemForDocument(documentKey))
            return ("", "");

        if (SmilesStore.IsNegativelyCached(s))
            return ("", "");

        return SmilesStore.GetOrFetchSingleFlight(s, key => FetchCompoundFromPubChemAsync(key, timeoutMs));
    }

    private static async Task<(string CompoundName, string IupacName)> FetchCompoundFromPubChemAsync(string smiles, int timeoutMs)
    {
        bool transientFailure = false;
        try
        {
            using var cts = new CancellationTokenSource(Math.Max(500, timeoutMs));
            using var resp = await HttpRetryTransport.SendPubChemWithRateLimitAndRetryAsync(
                () => new HttpRequestMessage(HttpMethod.Post, "https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/smiles/property/Title,IUPACName/JSON")
                {
                    Content = new StringContent("smiles=" + Uri.EscapeDataString(smiles), Encoding.UTF8, "application/x-www-form-urlencoded")
                },
                cts.Token).ConfigureAwait(false);

            if (!resp.IsSuccessStatusCode)
            {
                SmilesStore.RecordNegative(smiles, isTransient: HttpRetryTransport.IsTransientStatus(resp.StatusCode));
                return ("", "");
            }

            var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            var firstProp = TryExtractFirstPropertyRow(json);
            if (firstProp != null)
            {
                var title = JsonHelper.GetTrimmedString(firstProp, "Title") ?? "";
                var iupac = JsonHelper.GetTrimmedString(firstProp, "IUPACName") ?? "";
                if (!string.IsNullOrEmpty(title) || !string.IsNullOrEmpty(iupac))
                {
                    SmilesStore.Put(smiles, (title, iupac));
                    return (title, iupac);
                }
            }
        }
        catch
        {
            transientFailure = true;
        }

        SmilesStore.RecordNegative(smiles, isTransient: transientFailure);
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

        return NameToSmilesStore.TryGetCached(q, out var cached) ? cached : null;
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
        if (OfflineCompoundCatalog.IsNumericTriplet(q) && !OfflineCompoundCatalog.IsValidCasNumber(q))
            return null;

        var offline = ResolveNameToSmilesOffline(q);
        if (!string.IsNullOrEmpty(offline))
            return offline;

        if (!NetworkPolicyManager.CanUsePubChemForDocument(documentKey))
            return null;

        if (NameToSmilesStore.IsNegativelyCached(q))
            return null;

        var fetched = NameToSmilesStore.GetOrFetchSingleFlight(q, key => FetchNameToSmilesFromPubChemAsync(key, timeoutMs));
        return string.IsNullOrEmpty(fetched) ? null : fetched;
    }

    private static async Task<string> FetchNameToSmilesFromPubChemAsync(string query, int timeoutMs)
    {
        bool transientFailure = false;
        try
        {
            using var cts = new CancellationTokenSource(Math.Max(500, timeoutMs));
            var url = $"https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/name/{Uri.EscapeDataString(query)}/property/IsomericSMILES,CanonicalSMILES,ConnectivitySMILES/JSON";
            using var resp = await HttpRetryTransport.SendPubChemWithRateLimitAndRetryAsync(
                () => new HttpRequestMessage(HttpMethod.Get, url),
                cts.Token).ConfigureAwait(false);

            if (!resp.IsSuccessStatusCode)
            {
                NameToSmilesStore.RecordNegative(query, isTransient: HttpRetryTransport.IsTransientStatus(resp.StatusCode));
                return "";
            }

            var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            var firstProp = TryExtractFirstPropertyRow(json);
            if (firstProp != null)
            {
                string[] keys = ["IsomericSMILES", "CanonicalSMILES", "ConnectivitySMILES", "SMILES"];
                foreach (var k in keys)
                {
                    var smiles = JsonHelper.GetTrimmedString(firstProp, k);
                    if (!string.IsNullOrWhiteSpace(smiles))
                    {
                        NameToSmilesStore.Put(query, smiles!);
                        return smiles!;
                    }
                }
            }
        }
        catch
        {
            transientFailure = true;
        }

        NameToSmilesStore.RecordNegative(query, isTransient: transientFailure);
        return "";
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
            var data = JsonHelper.Deserialize<Dictionary<string, object>>(json!);
            if (!JsonHelper.TryGetDict(data, "InformationList", out var infoList) ||
                !JsonHelper.TryGetList(infoList, "Information", out var infoArr) ||
                infoArr == null || infoArr.Count == 0 ||
                infoArr[0] is not Dictionary<string, object> firstInfo ||
                !JsonHelper.TryGetList(firstInfo, "Synonym", out var synonyms) ||
                synonyms == null)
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

        return NameToSmilesStore.TryGetCached(q, out var cached) ? cached : null;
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

        return SmilesToCasStore.TryGetCached(s, out var cached) ? cached : null;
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

        if (SmilesToCasStore.IsNegativelyCached(s))
            return null;

        var fetched = SmilesToCasStore.GetOrFetchSingleFlight(s, key => FetchSmilesToCasFromPubChemAsync(key, timeoutMs));
        return string.IsNullOrEmpty(fetched) ? null : fetched;
    }

    private static async Task<string> FetchSmilesToCasFromPubChemAsync(string smiles, int timeoutMs)
    {
        bool transientFailure = false;
        try
        {
            using var cts = new CancellationTokenSource(Math.Max(500, timeoutMs));
            using var resp = await HttpRetryTransport.SendPubChemWithRateLimitAndRetryAsync(
                () => new HttpRequestMessage(HttpMethod.Post, "https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/smiles/synonyms/JSON")
                {
                    Content = new StringContent("smiles=" + Uri.EscapeDataString(smiles), Encoding.UTF8, "application/x-www-form-urlencoded")
                },
                cts.Token).ConfigureAwait(false);

            if (!resp.IsSuccessStatusCode)
            {
                SmilesToCasStore.RecordNegative(smiles, isTransient: HttpRetryTransport.IsTransientStatus(resp.StatusCode));
                return "";
            }

            var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            var cas = ExtractFirstValidCasFromSynonymsJson(json);
            if (!string.IsNullOrEmpty(cas))
            {
                SmilesToCasStore.Put(smiles, cas!);
                return cas!;
            }
        }
        catch
        {
            transientFailure = true;
        }

        SmilesToCasStore.RecordNegative(smiles, isTransient: transientFailure);
        return "";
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

        return CasToNameStore.TryGetCached(q, out var cached) ? cached : null;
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

        if (CasToNameStore.IsNegativelyCached(q))
            return null;

        var fetched = CasToNameStore.GetOrFetchSingleFlight(q, key => FetchCasToNameFromPubChemAsync(key, timeoutMs));
        return string.IsNullOrEmpty(fetched) ? null : fetched;
    }

    private static async Task<string> FetchCasToNameFromPubChemAsync(string cas, int timeoutMs)
    {
        bool transientFailure = false;
        try
        {
            using var cts = new CancellationTokenSource(Math.Max(500, timeoutMs));
            var url = $"https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/name/{Uri.EscapeDataString(cas)}/property/Title,IUPACName/JSON";
            using var resp = await HttpRetryTransport.SendPubChemWithRateLimitAndRetryAsync(
                () => new HttpRequestMessage(HttpMethod.Get, url),
                cts.Token).ConfigureAwait(false);

            if (!resp.IsSuccessStatusCode)
            {
                CasToNameStore.RecordNegative(cas, isTransient: HttpRetryTransport.IsTransientStatus(resp.StatusCode));
                return "";
            }

            var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            var firstProp = TryExtractFirstPropertyRow(json);
            if (firstProp != null)
            {
                var title = JsonHelper.GetTrimmedString(firstProp, "Title") ?? "";
                var iupac = JsonHelper.GetTrimmedString(firstProp, "IUPACName") ?? "";
                var name = !string.IsNullOrWhiteSpace(title) ? title : iupac;
                if (!string.IsNullOrWhiteSpace(name))
                {
                    CasToNameStore.Put(cas, name);
                    return name;
                }
            }
        }
        catch
        {
            transientFailure = true;
        }

        CasToNameStore.RecordNegative(cas, isTransient: transientFailure);
        return "";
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

        return NameToCasStore.TryGetCached(q, out var cached) ? cached : null;
    }

    /// <summary>
    /// Resolves a chemical name / IUPAC name / alias directly to its representative CAS Registry Number
    /// (offline catalog -> 30d cache -> opt-in PubChem synonyms).
    /// </summary>
    public static string? ResolveNameToCas(string? name, int timeoutMs = 3000, string? documentKey = null)
    {
        if (string.IsNullOrWhiteSpace(name)) return null;
        var q = name!.Trim();
        if (OfflineCompoundCatalog.IsNumericTriplet(q))
            return OfflineCompoundCatalog.IsValidCasNumber(q) ? q : null;

        var offline = ResolveNameToCasOffline(q);
        if (!string.IsNullOrEmpty(offline))
            return offline;

        if (!NetworkPolicyManager.CanUsePubChemForDocument(documentKey))
            return null;

        if (NameToCasStore.IsNegativelyCached(q))
            return null;

        var fetched = NameToCasStore.GetOrFetchSingleFlight(q, key => FetchNameToCasFromPubChemAsync(key, timeoutMs));
        return string.IsNullOrEmpty(fetched) ? null : fetched;
    }

    private static async Task<string> FetchNameToCasFromPubChemAsync(string name, int timeoutMs)
    {
        bool transientFailure = false;
        try
        {
            using var cts = new CancellationTokenSource(Math.Max(500, timeoutMs));
            var url = $"https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/name/{Uri.EscapeDataString(name)}/synonyms/JSON";
            using var resp = await HttpRetryTransport.SendPubChemWithRateLimitAndRetryAsync(
                () => new HttpRequestMessage(HttpMethod.Get, url),
                cts.Token).ConfigureAwait(false);

            if (!resp.IsSuccessStatusCode)
            {
                NameToCasStore.RecordNegative(name, isTransient: HttpRetryTransport.IsTransientStatus(resp.StatusCode));
                return "";
            }

            var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            var cas = ExtractFirstValidCasFromSynonymsJson(json);
            if (!string.IsNullOrEmpty(cas))
            {
                NameToCasStore.Put(name, cas!);
                return cas!;
            }
        }
        catch
        {
            transientFailure = true;
        }

        NameToCasStore.RecordNegative(name, isTransient: transientFailure);
        return "";
    }
}
