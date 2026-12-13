using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.Net.Http;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;

namespace Smiles2Img.Network;

/// <summary>
/// Dedicated RCSB PDB REST API client for resolving macromolecular entry titles and
/// molecular weights (kDa) from 4-character PDB IDs, with in-memory caching,
/// negative caching, and single-flight deduplication.
/// </summary>
public static class RcsbPdbClient
{
    private const int PdbCacheLimit = 2048;

    private static readonly ConcurrentDictionary<string, (string Title, double? WeightKDa, long SavedUtcTicks)> PdbCache = new(StringComparer.OrdinalIgnoreCase);
    private static readonly ConcurrentDictionary<string, long> FailedPdbLookupUtcTicks = new(StringComparer.OrdinalIgnoreCase);
    private static readonly ConcurrentDictionary<string, Lazy<Task<(string Title, double? WeightKDa)>>> InFlightPdb = new(StringComparer.OrdinalIgnoreCase);

    [ThreadStatic]
    private static JavaScriptSerializer? _threadSerializer;
    private static JavaScriptSerializer Serializer => _threadSerializer ??= new JavaScriptSerializer { MaxJsonLength = int.MaxValue };

    public static void ClearNegativeCache() => FailedPdbLookupUtcTicks.Clear();

    public static void ClearCache()
    {
        PdbCache.Clear();
        FailedPdbLookupUtcTicks.Clear();
    }

    /// <summary>
    /// Resolves cached macromolecule title and weight from local memory without performing any network call.
    /// </summary>
    public static (string Title, double? WeightKDa) ResolvePdbOffline(string? pdbId)
    {
        if (string.IsNullOrWhiteSpace(pdbId)) return ("", null);
        var id = pdbId!.Trim().ToUpperInvariant();

        if (PdbCache.TryGetValue(id, out var cached))
        {
            if (!PubChemResolver.IsCacheExpired(cached.SavedUtcTicks))
                return (cached.Title, cached.WeightKDa);
            PdbCache.TryRemove(id, out _);
        }

        return ("", null);
    }

    /// <summary>
    /// Resolves macromolecule title and molecular weight in kDa from RCSB PDB given a PDB ID.
    /// External requests are gated by NetworkPolicyManager (default OFF).
    /// </summary>
    public static (string Title, double? WeightKDa) ResolvePdb(string? pdbId, int timeoutMs = 2500, string? documentKey = null)
    {
        if (string.IsNullOrWhiteSpace(pdbId)) return ("", null);
        var id = pdbId!.Trim().ToUpperInvariant();

        var cached = ResolvePdbOffline(id);
        if (!string.IsNullOrEmpty(cached.Title) || cached.WeightKDa.HasValue)
            return cached;

        if (!NetworkPolicyManager.CanUsePubChemForDocument(documentKey))
            return ("", null);

        if (PubChemResolver.IsNegativelyCached(FailedPdbLookupUtcTicks, id))
            return ("", null);

        var lazy = InFlightPdb.GetOrAdd(id, key => new Lazy<Task<(string, double?)>>(
            () => FetchPdbFromRcsbAsync(key, timeoutMs),
            LazyThreadSafetyMode.ExecutionAndPublication));

        try
        {
            return lazy.Value.GetAwaiter().GetResult();
        }
        finally
        {
            InFlightPdb.TryRemove(id, out _);
        }
    }

    private static async Task<(string Title, double? WeightKDa)> FetchPdbFromRcsbAsync(string id, int timeoutMs)
    {
        bool transientFailure = false;
        try
        {
            using var cts = new CancellationTokenSource(timeoutMs);
            var url = $"https://data.rcsb.org/rest/v1/core/entry/{Uri.EscapeDataString(id)}";
            using var resp = await PubChemResolver.SendHttpWithRetryAsync(
                () => new HttpRequestMessage(HttpMethod.Get, url),
                cts.Token).ConfigureAwait(false);

            if (!resp.IsSuccessStatusCode)
            {
                PubChemResolver.RecordNegativeCache(FailedPdbLookupUtcTicks, id, isTransient: PubChemResolver.IsTransientStatus(resp.StatusCode));
                return ("", null);
            }

            var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            var data = Serializer.Deserialize<Dictionary<string, object>>(json);
            if (data != null)
            {
                string title = "";
                double? mw = null;

                if (data.TryGetValue("struct", out var structObj) && structObj is Dictionary<string, object> structDict &&
                    structDict.TryGetValue("title", out var t) && t != null)
                {
                    title = t.ToString()!.Trim();
                }

                if (data.TryGetValue("rcsb_entry_info", out var infoObj) && infoObj is Dictionary<string, object> infoDict &&
                    infoDict.TryGetValue("molecular_weight", out var w) && w != null &&
                    double.TryParse(Convert.ToString(w, CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture, out var mwVal))
                {
                    mw = mwVal;
                }

                if (PdbCache.Count >= PdbCacheLimit) PdbCache.Clear();
                PdbCache[id] = (title, mw, DateTime.UtcNow.Ticks);
                FailedPdbLookupUtcTicks.TryRemove(id, out _);
                return (title, mw);
            }
        }
        catch
        {
            transientFailure = true;
        }

        PubChemResolver.RecordNegativeCache(FailedPdbLookupUtcTicks, id, isTransient: transientFailure);
        return ("", null);
    }
}
