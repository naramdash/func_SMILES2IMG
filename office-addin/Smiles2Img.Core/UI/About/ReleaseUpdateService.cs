using System;
using System.Collections.Generic;
using System.Net.Http;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
using Smiles2Img.Common;
using Smiles2Img.Network;

namespace Smiles2Img.UI;

/// <summary>
/// Product version inspection, SemVer comparison, and GitHub Releases latest-tag lookup
/// backed by <see cref="HttpRetryTransport"/> and <see cref="JsonHelper"/>.
/// </summary>
internal static class ReleaseUpdateService
{
    public const string RepoUrl = "https://github.com/naramdash/func_SMILES2IMG";
    public const string DocsUrl = "https://naramdash.github.io/func_SMILES2IMG/";
    private const string LatestReleaseApiUrl = "https://api.github.com/repos/naramdash/func_SMILES2IMG/releases/latest";

    public static string GetDocsUrl(string? appName = null)
    {
        if (string.Equals(appName, "Excel", StringComparison.OrdinalIgnoreCase))
            return DocsUrl + "excel/";
        if (string.Equals(appName, "Word", StringComparison.OrdinalIgnoreCase))
            return DocsUrl + "word/";
        if (string.Equals(appName, "PowerPoint", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(appName, "Ppt", StringComparison.OrdinalIgnoreCase))
            return DocsUrl + "powerpoint/";
        return DocsUrl;
    }

    public static string GetProductVersion()
    {
        try
        {
            var asm = typeof(AboutDialog).Assembly;
            var infoVer = asm.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion;
            if (!string.IsNullOrWhiteSpace(infoVer))
            {
                var v = infoVer!;
                var plusIdx = v.IndexOf('+');
                if (plusIdx > 0) v = v.Substring(0, plusIdx);
                return "v" + v;
            }
            var ver = asm.GetName().Version;
            return ver != null ? $"v{ver.Major}.{ver.Minor}.{ver.Build}" : "v2.0.0-preview.4";
        }
        catch
        {
            return "v2.0.0-preview.4";
        }
    }

    public static async Task<string?> FetchLatestGitHubReleaseTagAsync()
    {
        if (!NetworkPolicyManager.CanCheckUpdates) return null;
        try
        {
            using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(4));
            using var req = new HttpRequestMessage(HttpMethod.Get, LatestReleaseApiUrl);
            req.Headers.UserAgent.ParseAdd("func_SMILES2IMG");
            req.Headers.Accept.ParseAdd("application/vnd.github+json");

            using var resp = await HttpRetryTransport.SendOnceAsync(req, cts.Token).ConfigureAwait(false);
            if (!resp.IsSuccessStatusCode)
                return null;

            var json = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            if (JsonHelper.DeserializeObject(json) is Dictionary<string, object> root)
            {
                var tag = JsonHelper.GetString(root, "tag_name");
                if (!string.IsNullOrWhiteSpace(tag))
                    return tag!.Trim();
            }
        }
        catch { }
        return null;
    }

    public static bool IsNewerVersion(string? latestVersion, string? currentVersion)
    {
        if (string.IsNullOrWhiteSpace(latestVersion) || string.IsNullOrWhiteSpace(currentVersion))
            return false;

        SplitVersion(latestVersion!, out var latestBase, out var latestPre);
        SplitVersion(currentVersion!, out var currentBase, out var currentPre);

        // Only notify when a non-prerelease version supersedes current version
        if (!string.IsNullOrEmpty(latestPre))
            return false;

        int cmpBase = CompareNumericParts(latestBase, currentBase);
        if (cmpBase > 0) return true;
        if (cmpBase < 0) return false;

        return !string.IsNullOrEmpty(currentPre);
    }

    internal static void SplitVersion(string verStr, out string baseVer, out string preRelease)
    {
        var clean = verStr.Trim().TrimStart('v', 'V');
        var plusIdx = clean.IndexOf('+');
        if (plusIdx >= 0) clean = clean.Substring(0, plusIdx);

        var hyphenIdx = clean.IndexOf('-');
        if (hyphenIdx >= 0)
        {
            baseVer = clean.Substring(0, hyphenIdx).Trim();
            preRelease = clean.Substring(hyphenIdx + 1).Trim();
        }
        else
        {
            baseVer = clean.Trim();
            preRelease = string.Empty;
        }
    }

    internal static int CompareNumericParts(string a, string b)
    {
        var partsA = a.Split('.');
        var partsB = b.Split('.');
        int max = Math.Max(partsA.Length, partsB.Length);
        for (int i = 0; i < max; i++)
        {
            int numA = i < partsA.Length && int.TryParse(partsA[i], out var na) ? na : 0;
            int numB = i < partsB.Length && int.TryParse(partsB[i], out var nb) ? nb : 0;
            if (numA != numB) return numA.CompareTo(numB);
        }
        return 0;
    }
}
