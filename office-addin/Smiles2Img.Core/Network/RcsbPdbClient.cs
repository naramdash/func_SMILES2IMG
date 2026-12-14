using System;
using System.Collections.Generic;
using System.Net.Http;
using System.Threading;
using System.Threading.Tasks;
using Smiles2Img.Common;

namespace Smiles2Img.Network;

/// <summary>
/// Dedicated RCSB PDB REST API client for resolving macromolecular entry titles and
/// molecular weights (kDa) from 4-character PDB IDs, backed by bounded LRU caching,
/// negative TTL caching, and single-flight deduplication.
/// </summary>
public static class RcsbPdbClient
{
    private const int PdbCacheLimit = 2048;

    private static readonly CachedSingleFlightStore<(string Title, double? WeightKDa)> PdbStore =
        new(PdbCacheLimit, PdbCacheLimit, StringComparer.OrdinalIgnoreCase);

    public static void ClearNegativeCache() => PdbStore.ClearNegative();

    public static void ClearCache() => PdbStore.ClearMemoryOnly();

    /// <summary>
    /// Resolves cached macromolecule title and weight from local memory without performing any network call.
    /// </summary>
    public static (string Title, double? WeightKDa) ResolvePdbOffline(string? pdbId)
    {
        if (string.IsNullOrWhiteSpace(pdbId)) return ("", null);
        var id = pdbId!.Trim().ToUpperInvariant();
        return PdbStore.TryGetCached(id, out var cached) ? cached : ("", null);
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

        if (PdbStore.IsNegativelyCached(id))
            return ("", null);

        return PdbStore.GetOrFetchSingleFlight(id, key => FetchPdbFromRcsbAsync(key, timeoutMs));
    }

    private static async Task<(string Title, double? WeightKDa)> FetchPdbFromRcsbAsync(string id, int timeoutMs)
    {
        bool transientFailure = false;
        try
        {
            using var cts = new CancellationTokenSource(Math.Max(500, timeoutMs));
            var url = $"https://data.rcsb.org/rest/v1/core/entry/{Uri.EscapeDataString(id)}";
            using var resp = await HttpRetryTransport.SendWithRetryAsync(
                () => new HttpRequestMessage(HttpMethod.Get, url),
                cts.Token).ConfigureAwait(false);

            if (!resp.IsSuccessStatusCode)
            {
                PdbStore.RecordNegative(id, isTransient: HttpRetryTransport.IsTransientStatus(resp.StatusCode));
                return ("", null);
            }

            var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            var data = JsonHelper.Deserialize<Dictionary<string, object>>(json);
            if (data != null)
            {
                string title = "";
                double? mw = null;

                if (JsonHelper.TryGetDict(data, "struct", out var structDict))
                    title = JsonHelper.GetTrimmedString(structDict, "title") ?? "";

                if (JsonHelper.TryGetDict(data, "rcsb_entry_info", out var infoDict) &&
                    JsonHelper.TryGetDouble(infoDict, "molecular_weight", out var mwVal))
                {
                    mw = mwVal;
                }

                PdbStore.Put(id, (title, mw));
                return (title, mw);
            }
        }
        catch
        {
            transientFailure = true;
        }

        PdbStore.RecordNegative(id, isTransient: transientFailure);
        return ("", null);
    }
}
