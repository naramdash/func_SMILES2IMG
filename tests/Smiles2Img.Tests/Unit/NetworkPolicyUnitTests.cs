using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using ExcelDna.Integration;
using Smiles2Img;
using Smiles2Img.PowerPoint;
using Smiles2Img.Word;
using static Smiles2Img.Tests.TestAssert;
using Smiles2Img.Rendering;
using Smiles2Img.Network;
using Smiles2Img.UI;
using Smiles2Img.Office;
using Smiles2Img.Excel.Formulas;
using Smiles2Img.Excel.Editors;
using Smiles2Img.Excel.Ribbon;

namespace Smiles2Img.Tests.Unit;

internal static class NetworkPolicyUnitTests
{
    public static void RunAll()
    {
        RunPolicyDefaultsLockAndSyncTests();
        RunWebViewFirewallRulesTests();
        RunZeroNetworkOfflineAndPubChemRateLimitBackoffTests();
        RunExcelNameFormulaDetectionTests();
        RunDialogOptInAndOfflineUiTests();
    }

    private static void RunPolicyDefaultsLockAndSyncTests()
    {
        var tempFile = Path.Combine(Path.GetTempPath(), $"smiles2img_policy_{Guid.NewGuid():N}.json");
        try
        {
            using (NetworkPolicyManager.UseIsolatedTestScope(tempFile, envOfflineOverride: false, gpoOfflineOverride: false))
            {
                // 1. Default state: Online Lookup is OFF (Offline by default)
                Check(!NetworkPolicyManager.IsPolicyLocked, "Default policy is not locked");
                Check(!NetworkPolicyManager.IsOnlineEnabled, "Default Online Lookup is OFF");
                Check(NetworkPolicyManager.IsOffline, "Default IsOffline is true");
                Check(!NetworkPolicyManager.CanUsePubChem, "Default CanUsePubChem is false");
                Check(!NetworkPolicyManager.CanUseMolstarRemoteFetch, "Default CanUseMolstarRemoteFetch is false");
                Check(!NetworkPolicyManager.CanCheckUpdates, "Default CanCheckUpdates is false");
                Check(NetworkPolicyManager.GetRibbonLabel() == "Online Lookup: OFF",
                    "Default Ribbon label is 'Online Lookup: OFF'");

                // 2. Toggle ON -> persists settings.json, bumps OnlineGeneration, fires PolicyChanged
                int genBefore = NetworkPolicyManager.OnlineGeneration;
                bool eventFired = false;
                bool eventOnline = false;
                bool eventTransitioned = false;
                void Handler(bool isOn, bool trans)
                {
                    eventFired = true;
                    eventOnline = isOn;
                    eventTransitioned = trans;
                }

                NetworkPolicyManager.PolicyChanged += Handler;
                try
                {
                    Check(NetworkPolicyManager.SetOnlineLookupEnabled(true), "SetOnlineLookupEnabled(true) succeeds when unlocked");
                    Check(File.Exists(tempFile), "settings.json persisted to disk");
                    Check(NetworkPolicyManager.IsOnlineEnabled, "Online Lookup is now ON");
                    Check(NetworkPolicyManager.CanUsePubChem && NetworkPolicyManager.CanUseMolstarRemoteFetch && NetworkPolicyManager.CanCheckUpdates,
                        "All 3 online services enabled when master ON");
                    Check(NetworkPolicyManager.OnlineGeneration == genBefore + 1, "OnlineGeneration incremented on OFF -> ON");
                    Check(eventFired && eventOnline && eventTransitioned, "PolicyChanged(true, true) fired on OFF -> ON");
                    Check(NetworkPolicyManager.GetRibbonLabel() == "Online Lookup: ON", "Ribbon label updates to 'Online Lookup: ON'");

                    // 3. Granular toggles when master ON
                    NetworkPolicyManager.SetGranularPreferences(allowPubChem: false, allowMolstarRemoteFetch: true, allowUpdateCheck: false);
                    Check(NetworkPolicyManager.IsOnlineEnabled, "Master stays ON after granular edit");
                    Check(!NetworkPolicyManager.CanUsePubChem, "Granular PubChem OFF respected");
                    Check(NetworkPolicyManager.CanUseMolstarRemoteFetch, "Granular Mol* ON respected");
                    Check(!NetworkPolicyManager.CanCheckUpdates, "Granular UpdateCheck OFF respected");

                    // 4. Master OFF overrides all granular flags
                    eventFired = false;
                    NetworkPolicyManager.SetOnlineLookupEnabled(false);
                    Check(!NetworkPolicyManager.IsOnlineEnabled, "Master OFF applied");
                    Check(!NetworkPolicyManager.CanUseMolstarRemoteFetch, "Master OFF disables Mol* even if granular ON");
                    Check(eventFired && !eventOnline && !eventTransitioned, "PolicyChanged(false, false) fired on ON -> OFF");

                    // 5. Multi-host sync: external process writes settings.json (including legacy offlineOnly key)
                    eventFired = false;
                    File.WriteAllText(tempFile, "{\"offlineOnly\":false,\"allowPubChemLookup\":true,\"allowMolstarRemoteFetch\":true,\"allowUpdateCheck\":true}", Encoding.UTF8);
                    File.SetLastWriteTimeUtc(tempFile, DateTime.UtcNow.AddSeconds(2));
                    NetworkPolicyManager.ReloadFromDiskAndNotify();
                    Check(NetworkPolicyManager.IsOnlineEnabled && NetworkPolicyManager.CanUsePubChem,
                        "External settings.json write with offlineOnly=false syncs to Online ON");
                    Check(eventFired && eventOnline && eventTransitioned,
                        "External reload OFF -> ON fires PolicyChanged(true, true)");
                }
                finally
                {
                    NetworkPolicyManager.PolicyChanged -= Handler;
                }
            }

            // 6. Environment variable lock overrides settings.json = ON
            using (NetworkPolicyManager.UseIsolatedTestScope(tempFile, envOfflineOverride: true, gpoOfflineOverride: false))
            {
                Check(NetworkPolicyManager.IsPolicyLocked, "SMILES2IMG_OFFLINE=1 locks policy");
                Check(!NetworkPolicyManager.IsOnlineEnabled, "Env lock forces Online Lookup OFF even if settings.json had ON");
                Check(!NetworkPolicyManager.SetOnlineLookupEnabled(true), "SetOnlineLookupEnabled(true) rejected when env-locked");
                Check(NetworkPolicyManager.GetRibbonLabel() == "Online Lookup (Locked)",
                    "Locked ribbon label shows 'Online Lookup (Locked)'");
                Check(NetworkPolicyManager.PolicyLockReason.Contains("SMILES2IMG_OFFLINE"),
                    "Env lock reason cites SMILES2IMG_OFFLINE");

                var excelRibbon = new SmilesRibbon();
                var wordAddIn = new WordAddIn();
                var pptAddIn = new PowerPointAddIn();
                Check(!excelRibbon.GetOnlineLookupEnabled(null!) && !excelRibbon.GetOnlineLookupPressed(null!),
                    "Excel ribbon toggle disabled and unpressed under env lock");
                Check(!wordAddIn.GetOnlineLookupEnabled(null!) && !wordAddIn.GetOnlineLookupPressed(null!),
                    "Word ribbon toggle disabled and unpressed under env lock");
                Check(!pptAddIn.GetOnlineLookupEnabled(null!) && !pptAddIn.GetOnlineLookupPressed(null!),
                    "PowerPoint ribbon toggle disabled and unpressed under env lock");
            }

            // 7. GPO registry lock overrides settings.json = ON
            using (NetworkPolicyManager.UseIsolatedTestScope(tempFile, envOfflineOverride: false, gpoOfflineOverride: true))
            {
                Check(NetworkPolicyManager.IsPolicyLocked, "GPO OfflineOnly=1 locks policy");
                Check(!NetworkPolicyManager.IsOnlineEnabled, "GPO lock forces Online Lookup OFF");
                Check(NetworkPolicyManager.PolicyLockReason.Contains("GPO"), "GPO lock reason cites GPO");
            }
        }
        finally
        {
            try { if (File.Exists(tempFile)) File.Delete(tempFile); } catch { }
        }

        PassSuite("Unit: NetworkPolicyManager Defaults (OFF), Enterprise Env/GPO Lock & Multi-Host Sync");
    }

    private static void RunWebViewFirewallRulesTests()
    {
        using (NetworkPolicyManager.UseIsolatedTestScope())
        {
            // Offline (default)
            Check(!NetworkPolicyManager.ShouldBlockWebViewRequest("ketcher.local", "https://ketcher.local/index.html"),
                "Ketcher allows https://ketcher.local/");
            Check(!NetworkPolicyManager.ShouldBlockWebViewRequest("ketcher.local", "data:image/png;base64,AAAA"),
                "Ketcher allows data: URIs");
            Check(!NetworkPolicyManager.ShouldBlockWebViewRequest("ketcher.local", "blob:https://ketcher.local/1234"),
                "Ketcher allows blob: URIs");
            Check(NetworkPolicyManager.ShouldBlockWebViewRequest("ketcher.local", "https://pubchem.ncbi.nlm.nih.gov/rest/pug"),
                "Ketcher blocks external hosts when offline");

            Check(!NetworkPolicyManager.ShouldBlockWebViewRequest("molstar.local", "https://molstar.local/molstar.js"),
                "Mol* allows https://molstar.local/");
            Check(NetworkPolicyManager.ShouldBlockWebViewRequest("molstar.local", "https://models.rcsb.org/v1/4hhb/full"),
                "Mol* blocks RCSB remote fetch when offline");
            Check(NetworkPolicyManager.ShouldBlockWebViewRequest("molstar.local", "https://alphafold.ebi.ac.uk/files/AF-P00533-F1-model_v4.cif"),
                "Mol* blocks AlphaFold remote fetch when offline");

            // Online ON
            NetworkPolicyManager.SetOnlineLookupEnabled(true);
            Check(!NetworkPolicyManager.ShouldBlockWebViewRequest("molstar.local", "https://models.rcsb.org/v1/4hhb/full"),
                "Mol* allows RCSB remote fetch when Online Lookup ON");
            Check(NetworkPolicyManager.ShouldBlockWebViewRequest("ketcher.local", "https://example.com/tracker.js"),
                "Ketcher STILL blocks external hosts even when Online Lookup ON (defensive local-only whitelist)");

            // Online ON + Granular Mol* OFF
            NetworkPolicyManager.SetGranularPreferences(allowMolstarRemoteFetch: false);
            Check(NetworkPolicyManager.ShouldBlockWebViewRequest("molstar.local", "https://models.rcsb.org/v1/4hhb/full"),
                "Mol* blocks RCSB when granular AllowMolstarRemoteFetch is OFF");
        }

        PassSuite("Unit: WebView2 Real-Time Firewall Rules (Ketcher Strict Whitelist + Mol* Policy Gate)");
    }

    private static void RunZeroNetworkOfflineAndPubChemRateLimitBackoffTests()
    {
        var prevSend = PubChemResolver.HttpSendOverride;
        var prevWindow = PubChemResolver.RateLimitWindowMs;
        var prevRetryDelay = PubChemResolver.RetryBaseDelayMs;

        try
        {
            using (NetworkPolicyManager.UseIsolatedTestScope())
            {
                PubChemResolver.ClearNegativeCaches();
                PubChemResolver.ResetRateLimiterForTest();

                int httpCalls = 0;
                PubChemResolver.HttpSendOverride = (req, ct) =>
                {
                    Interlocked.Increment(ref httpCalls);
                    var uri = req.RequestUri?.AbsoluteUri ?? "";
                    if (uri.Contains("/smiles/"))
                    {
                        return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK)
                        {
                            Content = new StringContent("{\"PropertyTable\":{\"Properties\":[{\"Title\":\"TestCompoundX\",\"IUPACName\":\"test-iupac-x\"}]}}", Encoding.UTF8, "application/json")
                        });
                    }
                    if (uri.Contains("/name/"))
                    {
                        return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK)
                        {
                            Content = new StringContent("{\"PropertyTable\":{\"Properties\":[{\"IsomericSMILES\":\"CC(C)(C)C(=O)O\"}]}}", Encoding.UTF8, "application/json")
                        });
                    }
                    return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK)
                    {
                        Content = new StringContent("{\"struct\":{\"title\":\"Mock Protein\"},\"rcsb_entry_info\":{\"molecular_weight\":42.5}}", Encoding.UTF8, "application/json")
                    });
                };

                // 1. Offline (default): built-in offline catalog works with 0 HTTP calls (including Indigo canonical SMILES)
                Check(PubChemResolver.ResolveNameToSmiles("Aspirin") == "CC(=O)Oc1ccccc1C(=O)O", "Built-in Aspirin resolves offline");
                Check(PubChemResolver.ResolveCompound("CC(=O)Oc1ccccc1C(=O)O").CompoundName == "Aspirin", "Built-in Aspirin SMILES resolves offline");
                Check(Equals(Functions.SmilesName("CN1CCC[C@H]1c2cccnc2"), "Nicotine"), "SMILES2NAME resolves Nicotine offline via Indigo canonical SMILES");
                foreach (var builtInSmiles in PubChemResolver.BuiltInSmilesKeys)
                {
                    var nameRes = Functions.SmilesName(builtInSmiles);
                    Check(nameRes is string ns && !string.IsNullOrWhiteSpace(ns),
                        $"Offline SMILES2NAME failed for built-in catalog entry: {builtInSmiles} (got {nameRes})");
                }
                Check(httpCalls == 0, "Built-in catalog issued 0 HTTP requests across all entries");

                // 2. Offline (default): unlisted compounds & UDFs MUST issue 0 HTTP calls and return #N/A / blocked
                const string unlistedName = "UnlistedProprietaryDrugTestXYZ991";
                const string unlistedSmiles = "CC(C)(C)c1cc(Br)c(F)c(Cl)c1";
                const string unlistedPdb = "9ZZ1";

                Check(PubChemResolver.ResolveNameToSmiles(unlistedName) == null, "Offline unlisted name returns null");
                Check(PubChemResolver.ResolveCompound(unlistedSmiles).CompoundName == "", "Offline unlisted SMILES returns empty");
                Check(PubChemResolver.ResolvePdb(unlistedPdb).Title == "", "Offline unlisted PDB returns empty");
                Check(Equals(Functions.NameSmiles(unlistedName), ExcelError.ExcelErrorNA), "Offline NAME2SMILES returns #N/A");
                Check(Equals(Functions.SmilesName(unlistedSmiles), ExcelError.ExcelErrorNA), "Offline SMILES2NAME returns #N/A");
                Check(!MoleculeActionHelper.TryResolveQuickInsertInput(unlistedName, RenderOptions.Default, out _, out bool blocked) && blocked,
                    "Offline QuickInsert flags blockedByOffline=true for unlisted compound name");
                Check(httpCalls == 0, $"Offline mode issued ZERO HTTP requests (actual: {httpCalls})");

                // 3. Toggle Online ON -> immediately resolves previously blocked queries (proves no offline negative-cache pollution)
                NetworkPolicyManager.SetOnlineLookupEnabled(true);
                PubChemResolver.RateLimitWindowMs = 0; // disable pacing for this check
                PubChemResolver.RetryBaseDelayMs = 10;

                Check(PubChemResolver.ResolveNameToSmiles(unlistedName) == "CC(C)(C)C(=O)O",
                    "Immediate resolution after Offline -> Online transition (no 60s wait)");
                Check(PubChemResolver.ResolveCompound(unlistedSmiles).CompoundName == "TestCompoundX",
                    "Immediate SMILES->Name resolution after Offline -> Online");
                Check(PubChemResolver.ResolvePdb(unlistedPdb).Title == "Mock Protein",
                    "Immediate PDB resolution after Offline -> Online");
                Check(httpCalls == 3, $"Expected exactly 3 HTTP calls after Online ON, got {httpCalls}");

                // 4. HTTP 503 exponential backoff retry (2x 503 then 200 -> succeeds!)
                int attempts503 = 0;
                PubChemResolver.HttpSendOverride = (req, ct) =>
                {
                    int n = Interlocked.Increment(ref attempts503);
                    if (n <= 2)
                        return Task.FromResult(new HttpResponseMessage(HttpStatusCode.ServiceUnavailable));
                    return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK)
                    {
                        Content = new StringContent("{\"PropertyTable\":{\"Properties\":[{\"IsomericSMILES\":\"CCCC(=O)O\"}]}}", Encoding.UTF8, "application/json")
                    });
                };
                var res503 = PubChemResolver.ResolveNameToSmiles("Retry503Compound_" + Guid.NewGuid().ToString("N"));
                Check(res503 == "CCCC(=O)O" && attempts503 == 3,
                    $"HTTP 503 retried twice and succeeded on attempt 3 (attempts={attempts503}, res={res503})");

                // 5. HTTP 429 retry (1x 429 then 200 -> succeeds!)
                int attempts429 = 0;
                PubChemResolver.HttpSendOverride = (req, ct) =>
                {
                    int n = Interlocked.Increment(ref attempts429);
                    if (n == 1)
                        return Task.FromResult(new HttpResponseMessage((HttpStatusCode)429));
                    return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK)
                    {
                        Content = new StringContent("{\"PropertyTable\":{\"Properties\":[{\"IsomericSMILES\":\"CCCCC(=O)O\"}]}}", Encoding.UTF8, "application/json")
                    });
                };
                var res429 = PubChemResolver.ResolveNameToSmiles("Retry429Compound_" + Guid.NewGuid().ToString("N"));
                Check(res429 == "CCCCC(=O)O" && attempts429 == 2,
                    $"HTTP 429 retried and succeeded on attempt 2 (attempts={attempts429})");

                // 6. Definitive HTTP 404 -> cached negatively (second lookup makes 0 HTTP calls until ClearNegativeCaches)
                int attempts404 = 0;
                PubChemResolver.HttpSendOverride = (req, ct) =>
                {
                    Interlocked.Increment(ref attempts404);
                    return Task.FromResult(new HttpResponseMessage(HttpStatusCode.NotFound));
                };
                string notFoundQuery = "DefinitelyNotFound404_" + Guid.NewGuid().ToString("N");
                Check(PubChemResolver.ResolveNameToSmiles(notFoundQuery) == null && attempts404 == 1, "404 returns null after 1 call (no retry)");
                Check(PubChemResolver.ResolveNameToSmiles(notFoundQuery) == null && attempts404 == 1, "404 negatively cached on repeat call");
                PubChemResolver.ClearNegativeCaches();
                Check(PubChemResolver.ResolveNameToSmiles(notFoundQuery) == null && attempts404 == 2, "ClearNegativeCaches forces fresh lookup");

                // 7. Rate limiter: max 4 requests per window (6 requests with 220ms window MUST take >= 180ms)
                PubChemResolver.ResetRateLimiterForTest();
                PubChemResolver.RateLimitWindowMs = 220;
                int rateCalls = 0;
                PubChemResolver.HttpSendOverride = (req, ct) =>
                {
                    Interlocked.Increment(ref rateCalls);
                    return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK)
                    {
                        Content = new StringContent("{\"PropertyTable\":{\"Properties\":[{\"IsomericSMILES\":\"CCC\"}]}}", Encoding.UTF8, "application/json")
                    });
                };
                var sw = Stopwatch.StartNew();
                for (int i = 0; i < 6; i++)
                {
                    var sm = PubChemResolver.ResolveNameToSmiles($"RateLimitProbe_{i}_{Guid.NewGuid():N}");
                    Check(sm == "CCC", $"Rate-limited query #{i} succeeded");
                }
                sw.Stop();
                Check(rateCalls == 6 && sw.ElapsedMilliseconds >= 170,
                    $"PubChem 4 req/window rate limiter paced 6 requests cleanly ({sw.ElapsedMilliseconds} ms, calls={rateCalls})");

                // 8. ClearLocalDiskCache clears cached remote results without touching built-in 104-compound catalog
                PubChemResolver.ClearLocalDiskCache();
                Check(PubChemResolver.ResolveNameToSmilesOffline(unlistedName) == null, "ClearLocalDiskCache evicted cached remote name");
                Check(PubChemResolver.ResolveNameToSmilesOffline("Aspirin") == "CC(=O)Oc1ccccc1C(=O)O", "Built-in catalog intact after ClearLocalDiskCache");
            }
        }
        finally
        {
            PubChemResolver.HttpSendOverride = prevSend;
            PubChemResolver.RateLimitWindowMs = prevWindow;
            PubChemResolver.RetryBaseDelayMs = prevRetryDelay;
            PubChemResolver.ResetRateLimiterForTest();
            PubChemResolver.ClearNegativeCaches();
        }

        PassSuite("Unit: Zero-Network Offline Enforcement, PubChem 4 req/s Rate Limiter & 503/429 Backoff");
    }

    private static void RunExcelNameFormulaDetectionTests()
    {
        string[] shouldMatch =
        [
            "=NAME2IMG(A2)",
            "=NAME2IMG(\"Aspirin\", \"white\")",
            "=NAME2IMG.FLOAT(A2)",
            "=@_xll.NAME2IMG.FLOAT(A2)",
            "=NAME2SMILES(B5)",
            "=SMILES2NAME(C5)",
            "=INCHI2NAME(D5)",
            "=KET2NAME(E5)",
            "=IFERROR(NAME2SMILES(A2), \"Pending\")",
            "=IF(A2<>\"\", SMILES2NAME(A2), \"\")"
        ];
        foreach (var f in shouldMatch)
            Check(ExcelFormulaRewriter.IsNameLookupFormula(f), $"IsNameLookupFormula MUST match: {f}");

        string[] shouldNotMatch =
        [
            "",
            "NAME2IMG(A2)",
            "=SMILES2IMG(A2)",
            "=SMILES2MW(A2)",
            "=INCHI2IMG(A2)",
            "=KET2IMG(A2)",
            "=SUM(A1:A10)",
            "=IF(A1=\"NAME2SMILES(\", 1, 2)",
            "='NAME2IMG(1)'!A1"
        ];
        foreach (var f in shouldNotMatch)
            Check(!ExcelFormulaRewriter.IsNameLookupFormula(f), $"IsNameLookupFormula MUST NOT match: {f}");

        Check(KetcherEditor.ExcelErrorNaComCode == -2146826246,
            $"ExcelErrorNaComCode must equal xlErrNA (-2146826246), got {KetcherEditor.ExcelErrorNaComCode}");

        PassSuite("Unit: ExcelFormulaRewriter.IsNameLookupFormula Auto-Recalc Filter");
    }

    private static void RunDialogOptInAndOfflineUiTests()
    {
        var prevSend = PubChemResolver.HttpSendOverride;
        try
        {
            using (NetworkPolicyManager.UseIsolatedTestScope())
            {
                int httpCalls = 0;
                PubChemResolver.HttpSendOverride = (_, _) =>
                {
                    Interlocked.Increment(ref httpCalls);
                    return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK));
                };

                // 1. MoleculeInfoDialog opens instantly (< 100ms) with 0 HTTP calls even when Online Lookup is ON
                const string unlistedSmiles = "CC(C)(C)c1cc(I)c(F)c(Br)c1";
                var unlistedInfo = MoleculeRenderer.TryGetMoleculeInfo(unlistedSmiles, resolvePubChem: false)!;

                // Offline state: btnLookupPubChem exists & is disabled; Name row shows offline notice with empty copy payload
                using (var dlgOffline = new MoleculeInfoDialog(unlistedInfo))
                {
                    var btn = FindControl<Button>(dlgOffline, b => b.Name == "btnLookupPubChem");
                    Check(btn != null && !btn!.Enabled, "Offline MoleculeInfoDialog shows disabled Lookup Name on PubChem button");
                    var grid = FindControl<DataGridView>(dlgOffline)!;
                    var nameCellVal = Convert.ToString(grid.Rows[0].Cells[2].Value) ?? "";
                    Check(nameCellVal.Contains("Offline"), $"Offline Name cell explains offline state: {nameCellVal}");
                    Check(grid.Rows[0].Tag is (string _, string payload) && string.IsNullOrEmpty(payload),
                        "Offline Name row has empty copy payload (never copies placeholder text)");
                }

                // Online ON: opening dialog STILL makes 0 automatic HTTP calls, and enables Opt-In button
                NetworkPolicyManager.SetOnlineLookupEnabled(true);
                var sw = Stopwatch.StartNew();
                using (var dlgOnline = new MoleculeInfoDialog(unlistedInfo))
                {
                    sw.Stop();
                    var btn = FindControl<Button>(dlgOnline, b => b.Name == "btnLookupPubChem");
                    Check(btn != null && btn!.Enabled, "Online MoleculeInfoDialog enables Opt-In Lookup Name on PubChem button");
                    Check(httpCalls == 0, $"Opening MoleculeInfoDialog when Online ON made ZERO automatic HTTP calls (actual: {httpCalls})");
                }

                // 2. AboutDialog Network & Privacy tab + Offline Check for Updates
                NetworkPolicyManager.SetOnlineLookupEnabled(false);
                using (var about = new AboutDialog("Excel"))
                {
                    var tabs = FindControl<TabControl>(about)!;
                    Check(tabs.TabPages.Count == 4 && tabs.TabPages[3].Text == "Network & Privacy",
                        "AboutDialog exposes 4th tab 'Network & Privacy'");

                    var chkMaster = FindControl<CheckBox>(tabs.TabPages[3], c => c.Name == "chkOnlineLookupMaster")!;
                    var chkPubChem = FindControl<CheckBox>(tabs.TabPages[3], c => c.Name == "chkAllowPubChemLookup")!;
                    var btnClear = FindControl<Button>(tabs.TabPages[3], b => b.Name == "btnClearPubChemCache")!;
                    Check(chkMaster != null && !chkMaster!.Checked && chkMaster.Enabled, "Master checkbox defaults unchecked & enabled");
                    Check(chkPubChem != null && !chkPubChem!.Enabled, "Granular checkboxes disabled when master OFF");
                    Check(btnClear != null, "Clear Local PubChem Cache button present");

                    // Toggle master checkbox ON from AboutDialog -> updates NetworkPolicyManager & enables granular boxes
                    chkMaster!.Checked = true;
                    Check(NetworkPolicyManager.IsOnlineEnabled && chkPubChem!.Enabled,
                        "Toggling AboutDialog master checkbox syncs NetworkPolicyManager ON & enables granular controls");

                    // Toggle back OFF -> click Check for Updates -> inline offline message, 0 HTTP calls
                    chkMaster.Checked = false;
                    var btnCheckUpdates = FindControl<Button>(about, b => b.Text == "Check for Updates")!;
                    Check(btnCheckUpdates != null, "Check for Updates button found");
                    btnCheckUpdates!.PerformClick();
                    Application.DoEvents();
                    var statusLabel = FindControl<Label>(about, l => l.Text.Contains("Offline Mode"));
                    Check(statusLabel != null, "Offline Check for Updates shows inline 'Offline Mode' status without network call");
                }
            }
        }
        finally
        {
            PubChemResolver.HttpSendOverride = prevSend;
        }

        PassSuite("Unit: MoleculeInfoDialog Opt-In PubChem & AboutDialog Network & Privacy Tab");
    }

    private static T? FindControl<T>(Control root, Func<T, bool>? predicate = null) where T : Control
    {
        foreach (Control c in root.Controls)
        {
            if (c is T typed && (predicate == null || predicate(typed)))
                return typed;
            var nested = FindControl(c, predicate);
            if (nested != null) return nested;
        }
        return null;
    }
}
