using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Net;
using System.Net.Http;
using System.Threading;
using System.Threading.Tasks;

namespace Smiles2Img.Network;

/// <summary>
/// Shared HTTP transport with TLS 1.2 setup, exponential 429/503 retry backoff,
/// Retry-After support, and a 4 req/s sliding-window rate limiter for PubChem PUG REST.
/// Decouples PubChemResolver and RcsbPdbClient cleanly.
/// </summary>
internal static class HttpRetryTransport
{
    private const int PubChemMaxRequestsPerWindow = 4;
    private static readonly SemaphoreSlim PubChemRateGate = new(1, 1);
    private static readonly Queue<long> PubChemRequestTimestampsMs = new(PubChemMaxRequestsPerWindow + 1);
    private static readonly Stopwatch MonotonicClock = Stopwatch.StartNew();
    private static readonly HttpClient SharedHttpClient;

    // Test hooks for deterministic offline/rate-limit/backoff verification (internal only).
    internal static Func<HttpRequestMessage, CancellationToken, Task<HttpResponseMessage>>? HttpSendOverride { get; set; }
    internal static int RateLimitWindowMs { get; set; } = 1000;
    internal static int RetryBaseDelayMs { get; set; } = 350;

    static HttpRetryTransport()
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
    }

    internal static void ResetPubChemRateLimiterForTest()
    {
        PubChemRateGate.Wait();
        try { PubChemRequestTimestampsMs.Clear(); }
        finally { PubChemRateGate.Release(); }
    }

    internal static Task<HttpResponseMessage> SendOnceAsync(HttpRequestMessage request, CancellationToken ct)
    {
        var send = HttpSendOverride;
        return send != null
            ? send(request, ct)
            : SharedHttpClient.SendAsync(request, ct);
    }

    internal static Task<HttpResponseMessage> SendPubChemWithRateLimitAndRetryAsync(
        Func<HttpRequestMessage> requestFactory,
        CancellationToken ct)
        => SendWithRetryAsync(requestFactory, ct, WaitForPubChemRateSlotAsync);

    internal static async Task<HttpResponseMessage> SendWithRetryAsync(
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

    internal static bool IsTransientStatus(HttpStatusCode statusCode)
    {
        int code = (int)statusCode;
        return code == 429 || code == 503 || code == 502 || code == 504 || code == 500;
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
}
