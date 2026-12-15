using System;
using System.Linq;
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
    public static readonly Action[] Suites =
    [
        RunPolicyDefaultsLockAndSyncTests,
        RunPerFileCustomXmlAndIsolationTests,
        RunToastBrandingTests,
        RunWebViewFirewallRulesTests,
        RunZeroNetworkOfflineAndPubChemRateLimitBackoffTests,
        RunExcelNameFormulaDetectionTests,
        RunDialogOptInAndOfflineUiTests,
    ];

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
                    Check(!File.Exists(tempFile), "Master Online Lookup toggle does NOT write global onlineLookupEnabled to settings.json");
                    Check(NetworkPolicyManager.IsOnlineEnabled, "Online Lookup is now ON");
                    Check(NetworkPolicyManager.CanUsePubChem && NetworkPolicyManager.CanUseMolstarRemoteFetch && NetworkPolicyManager.CanCheckUpdates,
                        "All 3 online services enabled when master ON");
                    Check(NetworkPolicyManager.OnlineGeneration == genBefore + 1, "OnlineGeneration incremented on OFF -> ON");
                    Check(eventFired && eventOnline && eventTransitioned, "PolicyChanged(true, true) fired on OFF -> ON");
                    Check(NetworkPolicyManager.GetRibbonLabel() == "Online Lookup: ON", "Ribbon label updates to 'Online Lookup: ON'");

                    // 3. Granular toggles persist per-user preferences in settings.json when master ON
                    NetworkPolicyManager.SetGranularPreferences(allowPubChem: false, allowMolstarRemoteFetch: true, allowUpdateCheck: false);
                    Check(File.Exists(tempFile), "Granular preferences persisted to settings.json");
                    Check(!File.ReadAllText(tempFile, Encoding.UTF8).Contains("onlineLookupEnabled"),
                        "settings.json omits onlineLookupEnabled (per-file in CustomXMLParts only)");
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

                    // 5. Granular sync: external settings.json write syncs granular flags, while ignoring legacy onlineLookupEnabled/offlineOnly
                    eventFired = false;
                    File.WriteAllText(tempFile, "{\"onlineLookupEnabled\":true,\"offlineOnly\":false,\"allowPubChemLookup\":true,\"allowMolstarRemoteFetch\":false,\"allowUpdateCheck\":true}", Encoding.UTF8);
                    File.SetLastWriteTimeUtc(tempFile, DateTime.UtcNow.AddSeconds(2));
                    NetworkPolicyManager.ReloadFromDiskAndNotify();
                    Check(!NetworkPolicyManager.IsOnlineEnabled,
                        "Legacy onlineLookupEnabled/offlineOnly in settings.json does NOT force Online Lookup ON");
                    Check(NetworkPolicyManager.AllowPubChemLookup && !NetworkPolicyManager.AllowMolstarRemoteFetch && NetworkPolicyManager.AllowUpdateCheck,
                        "External settings.json write syncs granular per-user service flags");
                    Check(eventFired, "External granular reload fires PolicyChanged");
                }
                finally
                {
                    NetworkPolicyManager.PolicyChanged -= Handler;
                }
            }

            // 6. Environment variable lock overrides per-file ON state
            using (NetworkPolicyManager.UseIsolatedTestScope(tempFile, envOfflineOverride: true, gpoOfflineOverride: false))
            {
                NetworkPolicyManager.ActivateDocument("LockedDoc.xlsx", "LockedDoc.xlsx", storedOnlineState: true, forceReplaceState: true);
                Check(NetworkPolicyManager.IsPolicyLocked, "SMILES2IMG_OFFLINE=1 locks policy");
                Check(!NetworkPolicyManager.IsOnlineEnabled, "Env lock forces Online Lookup OFF even if file had CustomXMLParts=ON");
                Check(!NetworkPolicyManager.IsOnlineEnabledForDocument("LockedDoc.xlsx"), "Env lock forces per-document query OFF");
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

            // 7. GPO registry lock overrides per-file ON state
            using (NetworkPolicyManager.UseIsolatedTestScope(tempFile, envOfflineOverride: false, gpoOfflineOverride: true))
            {
                NetworkPolicyManager.ActivateDocument("LockedDoc2.docx", "LockedDoc2.docx", storedOnlineState: true, forceReplaceState: true);
                Check(NetworkPolicyManager.IsPolicyLocked, "GPO OfflineOnly=1 locks policy");
                Check(!NetworkPolicyManager.IsOnlineEnabled, "GPO lock forces Online Lookup OFF");
                Check(NetworkPolicyManager.PolicyLockReason.Contains("GPO"), "GPO lock reason cites GPO");
            }
        }
        finally
        {
            try { if (File.Exists(tempFile)) File.Delete(tempFile); } catch { }
        }

        PassSuite("Unit: NetworkPolicyManager Defaults (OFF), Enterprise Env/GPO Lock & Granular Settings Sync");
    }

    private static void RunPerFileCustomXmlAndIsolationTests()
    {
        var prevSend = PubChemResolver.HttpSendOverride;
        var prevWindow = PubChemResolver.RateLimitWindowMs;
        try
        {
            using (NetworkPolicyManager.UseIsolatedTestScope())
            {
                // 1. XML builder & parser round-trip
                var xmlOn = NetworkPolicyManager.BuildPolicyXml(true);
                var xmlOff = NetworkPolicyManager.BuildPolicyXml(false);
                Check(xmlOn.Contains(NetworkPolicyManager.CustomXmlNamespace), "Policy XML contains custom namespace");
                Check(NetworkPolicyManager.TryParsePolicyXml(xmlOn, out var pOn) && pOn, "TryParsePolicyXml parses ON");
                Check(NetworkPolicyManager.TryParsePolicyXml(xmlOff, out var pOff) && !pOff, "TryParsePolicyXml parses OFF");
                Check(!NetworkPolicyManager.TryParsePolicyXml("<OtherRoot onlineLookup=\"true\"/>", out _), "TryParsePolicyXml rejects wrong root");
                Check(!NetworkPolicyManager.TryParsePolicyXml("not-xml", out _), "TryParsePolicyXml rejects malformed XML");

                // 2. CustomXMLParts round-trip on mock Office document (Excel/Word/PowerPoint compatible)
                var docPublic = new FakeOfficeDocument();
                var docSecret = new FakeOfficeDocument();
                Check(NetworkPolicyManager.LoadFromCustomXmlParts(docPublic) == null, "New document has no policy CustomXMLPart (null -> OFF)");
                Check(NetworkPolicyManager.SaveToCustomXmlParts(docPublic, true) && docPublic.PolicyPartCount == 1,
                    "SaveToCustomXmlParts(true) stores 1 XML part");
                Check(NetworkPolicyManager.LoadFromCustomXmlParts(docPublic) == true,
                    "LoadFromCustomXmlParts reads back ON");
                Check(NetworkPolicyManager.SaveToCustomXmlParts(docPublic, false) && docPublic.PolicyPartCount == 0,
                    "SaveToCustomXmlParts(false) removes XML part cleanly");
                Check(NetworkPolicyManager.LoadFromCustomXmlParts(docPublic) == null,
                    "Removed policy CustomXMLPart reads back null (default OFF)");

                // 3. Per-document host provider + strict multi-document isolation
                var activeCtx = new ActiveDocumentContext("Public.xlsx", "Public.xlsx", docPublic);
                NetworkPolicyManager.RegisterActiveDocumentProvider(() => activeCtx);
                NetworkPolicyManager.ActivateDocument("Public.xlsx", "Public.xlsx", storedOnlineState: false, forceReplaceState: true);
                NetworkPolicyManager.RegisterDocumentState("Secret.xlsx", onlineEnabled: false);

                Check(!NetworkPolicyManager.IsOnlineEnabled, "Public.xlsx starts OFF");
                Check(NetworkPolicyManager.SetOnlineLookupEnabled(true, out var persisted) && persisted,
                    "Toggling ON persists to active document's CustomXMLParts");
                Check(docPublic.PolicyPartCount == 1 && docSecret.PolicyPartCount == 0,
                    "Only Public.xlsx received CustomXMLParts (Secret.xlsx untouched)");
                Check(NetworkPolicyManager.IsOnlineEnabled && NetworkPolicyManager.IsOnlineEnabledForDocument("Public.xlsx"),
                    "Public.xlsx is ON");
                Check(!NetworkPolicyManager.IsOnlineEnabledForDocument("Secret.xlsx"),
                    "Secret.xlsx stays strictly OFF while Public.xlsx is ON");

                // 4. PubChemResolver honors per-document key even while another document is active
                int httpCalls = 0;
                PubChemResolver.RateLimitWindowMs = 0;
                PubChemResolver.HttpSendOverride = (_, _) =>
                {
                    Interlocked.Increment(ref httpCalls);
                    return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK)
                    {
                        Content = new StringContent("{\"PropertyTable\":{\"Properties\":[{\"IsomericSMILES\":\"CCCC\"}]}}", Encoding.UTF8, "application/json")
                    });
                };
                var probeA = "DocIsolationProbe_" + Guid.NewGuid().ToString("N");
                var probeB = "DocIsolationProbe_" + Guid.NewGuid().ToString("N");

                Check(PubChemResolver.ResolveNameToSmiles(probeA, documentKey: "Secret.xlsx") == null && httpCalls == 0,
                    "OFF document issues 0 HTTP calls even while ON document is active");
                Check(PubChemResolver.ResolveNameToSmiles(probeA, documentKey: "Public.xlsx") == "CCCC" && httpCalls == 1,
                    "ON document resolves PubChem cleanly");

                // Switch active document to Secret.xlsx (OFF) -> Public.xlsx background query still allowed; Secret.xlsx blocked
                activeCtx = new ActiveDocumentContext("Secret.xlsx", "Secret.xlsx", docSecret);
                NetworkPolicyManager.ActivateDocument("Secret.xlsx", "Secret.xlsx", storedOnlineState: null);
                Check(!NetworkPolicyManager.IsOnlineEnabled && NetworkPolicyManager.ActiveDocumentName == "Secret.xlsx",
                    "Switching to Secret.xlsx updates active policy to OFF");
                Check(PubChemResolver.ResolveNameToSmiles(probeB, documentKey: "Secret.xlsx") == null && httpCalls == 1,
                    "Active Secret.xlsx (OFF) blocks PubChem");
                Check(PubChemResolver.ResolveNameToSmiles(probeB, documentKey: "Public.xlsx") == "CCCC" && httpCalls == 2,
                    "Background Public.xlsx (ON) still resolves using its own workbook policy");

                // Switching back to already-open Public.xlsx fires PolicyChanged(true, transitionedToOnline=false)
                bool switchEventFired = false;
                bool switchOnline = false;
                bool switchTransitioned = true;
                void SwitchHandler(bool on, bool trans) { switchEventFired = true; switchOnline = on; switchTransitioned = trans; }
                NetworkPolicyManager.PolicyChanged += SwitchHandler;
                try
                {
                    activeCtx = new ActiveDocumentContext("Public.xlsx", "Public.xlsx", docPublic);
                    NetworkPolicyManager.ActivateDocument("Public.xlsx", "Public.xlsx", storedOnlineState: NetworkPolicyManager.LoadFromCustomXmlParts(docPublic));
                    Check(switchEventFired && switchOnline && !switchTransitioned,
                        "Switching focus back to already-ON file updates ribbon without re-triggering OFF->ON auto-recalc");
                }
                finally
                {
                    NetworkPolicyManager.PolicyChanged -= SwitchHandler;
                }

                // 5. Rename (Save As) & PruneClosedDocuments
                NetworkPolicyManager.RenameDocumentState("Public.xlsx", "Renamed.xlsx", "Renamed.xlsx");
                Check(NetworkPolicyManager.IsOnlineEnabledForDocument("Renamed.xlsx") &&
                      !NetworkPolicyManager.IsOnlineEnabledForDocument("Public.xlsx") &&
                      NetworkPolicyManager.ActiveDocumentKey == "Renamed.xlsx",
                    "RenameDocumentState migrates policy cleanly on Save As");

                NetworkPolicyManager.PruneClosedDocuments(["Secret.xlsx"]);
                Check(!NetworkPolicyManager.IsOnlineEnabledForDocument("Renamed.xlsx") && !NetworkPolicyManager.HasActiveDocument,
                    "PruneClosedDocuments cleans up closed document state");
            }
        }
        finally
        {
            PubChemResolver.HttpSendOverride = prevSend;
            PubChemResolver.RateLimitWindowMs = prevWindow;
            PubChemResolver.ClearLocalDiskCache();
        }

        PassSuite("Unit: Per-File CustomXMLParts Persistence, Multi-Document Isolation & Lifecycle");
    }

    private static void RunToastBrandingTests()
    {
        var copied = FloatingToast.FormatToastText("SMILES", "CCO", ToastKind.Copied);
        Check(copied == "func_SMILES2IMG | Copied SMILES: CCO", $"Copied toast branded cleanly: {copied}");

        var info = FloatingToast.FormatToastText("Online Lookup: ON", "Saved in this workbook", ToastKind.Info);
        Check(info == "func_SMILES2IMG | Online Lookup: ON — Saved in this workbook" && !info.Contains("Copied"),
            $"Info toast branded cleanly without 'Copied': {info}");

        var warn = FloatingToast.FormatToastText("Online Lookup: ON (This File)", "Enabled by \"Report.xlsx\". Turn OFF on SMILES ribbon.", ToastKind.Warning);
        Check(warn.StartsWith("func_SMILES2IMG | Online Lookup: ON (This File) — Enabled by \"Report.xlsx\"", StringComparison.Ordinal),
            $"Open-file warning toast branded clearly with func_SMILES2IMG: {warn}");

        PassSuite("Unit: Branded func_SMILES2IMG Floating Toast Formatting (Copied / Info / Warning)");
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
                    if (uri.Contains("/synonyms/"))
                    {
                        return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK)
                        {
                            Content = new StringContent("{\"InformationList\":{\"Information\":[{\"CID\":5212,\"Synonym\":[\"TestCompoundX\",\"999-99-8\",\"139755-83-2\",\"CAS-139755-83-2\"]}]}}", Encoding.UTF8, "application/json")
                        });
                    }
                    if (uri.Contains("/smiles/"))
                    {
                        return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK)
                        {
                            Content = new StringContent("{\"PropertyTable\":{\"Properties\":[{\"Title\":\"TestCompoundX\",\"IUPACName\":\"test-iupac-x\"}]}}", Encoding.UTF8, "application/json")
                        });
                    }
                    if (uri.Contains("/name/") && uri.Contains("/property/Title,IUPACName"))
                    {
                        return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK)
                        {
                            Content = new StringContent("{\"PropertyTable\":{\"Properties\":[{\"Title\":\"Sildenafil\",\"IUPACName\":\"sildenafil-iupac\"}]}}", Encoding.UTF8, "application/json")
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

                // 1. Offline (default): built-in offline catalog works with 0 HTTP calls (including Indigo canonical SMILES & CAS)
                Check(PubChemResolver.ResolveNameToSmiles("Aspirin") == "CC(=O)Oc1ccccc1C(=O)O", "Built-in Aspirin resolves offline");
                Check(PubChemResolver.ResolveCompound("CC(=O)Oc1ccccc1C(=O)O").CompoundName == "Aspirin", "Built-in Aspirin SMILES resolves offline");
                Check(Equals(Functions.SmilesName("CN1CCC[C@H]1c2cccnc2"), "Nicotine"), "SMILES2NAME resolves Nicotine offline via Indigo canonical SMILES");
                Check(Equals(Functions.CasSmiles("50-78-2"), "CC(=O)Oc1ccccc1C(=O)O"), "CAS2SMILES resolves 50-78-2 offline");
                Check(Equals(Functions.SmilesCas("CC(=O)Oc1ccccc1C(=O)O"), "50-78-2"), "SMILES2CAS resolves Aspirin offline");
                MoleculeActionHelper.CopyCasNumber(online =>
                {
                    Check(!online, "CAS copy reads the selected structure without transmitting it");
                    return MoleculePropertyCalculator.TryGetMoleculeInfo("CC(=O)Oc1ccccc1C(=O)O");
                });
                Check(SafeClipboard.GetText() == "50-78-2", "CAS copy writes the local Aspirin result");
                Check(Equals(Functions.CasName("50-78-2"), "Aspirin"), "CAS2NAME resolves 50-78-2 offline");
                Check(Equals(Functions.NameCas("Aspirin"), "50-78-2"), "NAME2CAS resolves Aspirin offline");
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
                const string unlistedCas = "139755-83-2";
                const string unlistedPdb = "9ZZ1";
                var selectedMolecule = MoleculePropertyCalculator.TryGetMoleculeInfo(unlistedSmiles)!;
                var blockedCas = MoleculeActionHelper.ResolveCasForCopy(selectedMolecule, null);
                Check(blockedCas.Cas == null && blockedCas.Warning!.Contains("CAS not in local catalog"), "CAS copy explains offline catalog misses");
                foreach (var excluded in new[]
                {
                    new MoleculeInfo { Smiles = "CCO>>CC=O", IsReaction = true },
                    new MoleculeInfo { Smiles = "PDB:1CRN", IsMacromolecule = true },
                    new MoleculeInfo { Smiles = "*C", HasQueryOrDummyAtoms = true }
                })
                    Check(MoleculeActionHelper.ResolveCasForCopy(excluded, null).Warning!.Contains("small molecule"),
                        "CAS copy validates selection types before lookup");

                Check(PubChemResolver.ResolveNameToSmiles(unlistedName) == null, "Offline unlisted name returns null");
                Check(PubChemResolver.ResolveCompound(unlistedSmiles).CompoundName == "", "Offline unlisted SMILES returns empty");
                Check(RcsbPdbClient.ResolvePdb(unlistedPdb).Title == "", "Offline unlisted PDB returns empty");
                Check(Equals(Functions.NameSmiles(unlistedName), ExcelError.ExcelErrorNA), "Offline NAME2SMILES returns #N/A");
                Check(Equals(Functions.SmilesName(unlistedSmiles), ExcelError.ExcelErrorNA), "Offline SMILES2NAME returns #N/A");
                Check(Equals(Functions.CasSmiles(unlistedCas), ExcelError.ExcelErrorNA), "Offline CAS2SMILES returns #N/A");
                Check(Equals(Functions.SmilesCas(unlistedSmiles), ExcelError.ExcelErrorNA), "Offline SMILES2CAS returns #N/A");
                Check(Equals(Functions.CasName(unlistedCas), ExcelError.ExcelErrorNA), "Offline CAS2NAME returns #N/A");
                Check(Equals(Functions.NameCas(unlistedName), ExcelError.ExcelErrorNA), "Offline NAME2CAS returns #N/A");
                Check(!PasteStructureWorkflow.TryResolveInput(unlistedName, RenderOptions.Default, out _, out bool blocked) && blocked,
                    "Offline PasteStructure flags blockedByOffline=true for unlisted compound name");
                Check(httpCalls == 0, $"Offline mode issued ZERO HTTP requests (actual: {httpCalls})");

                // 3. Toggle Online ON -> immediately resolves previously blocked queries (proves no offline negative-cache pollution)
                NetworkPolicyManager.SetOnlineLookupEnabled(true);
                PubChemResolver.RateLimitWindowMs = 0; // disable pacing for this check
                PubChemResolver.RetryBaseDelayMs = 10;

                Check(PubChemResolver.ResolveNameToSmiles(unlistedName) == "CC(C)(C)C(=O)O",
                    "Immediate resolution after Offline -> Online transition (no 60s wait)");
                Check(PubChemResolver.ResolveCompound(unlistedSmiles).CompoundName == "TestCompoundX",
                    "Immediate SMILES->Name resolution after Offline -> Online");
                Check(RcsbPdbClient.ResolvePdb(unlistedPdb).Title == "Mock Protein",
                    "Immediate PDB resolution after Offline -> Online");
                Check(Equals(Functions.CasSmiles(unlistedCas), "CC(C)(C)C(=O)O"),
                    "Immediate CAS2SMILES resolution after Offline -> Online");
                Check(MoleculeActionHelper.ResolveCasForCopy(selectedMolecule, null).Cas == unlistedCas,
                    "CAS copy uses the first checksum-valid PubChem synonym");
                Check(Equals(Functions.SmilesCas(unlistedSmiles), "139755-83-2"),
                    "Immediate SMILES2CAS resolution after Offline -> Online (skips bad checksum 999-99-8)");
                Check(Equals(Functions.CasName(unlistedCas), "Sildenafil"),
                    "Immediate CAS2NAME resolution after Offline -> Online");
                Check(Equals(Functions.NameCas(unlistedName), "139755-83-2"),
                    "Immediate NAME2CAS resolution after Offline -> Online");
                Check(httpCalls == 7, $"Expected exactly 7 HTTP calls after Online ON, got {httpCalls}");
                NetworkPolicyManager.SetOnlineLookupEnabled(false);
                Check(MoleculeActionHelper.ResolveCasForCopy(selectedMolecule, null).Cas == unlistedCas && httpCalls == 7,
                    "CAS copy reuses the PubChem result with Online Lookup turned off");
                NetworkPolicyManager.SetOnlineLookupEnabled(true);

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

                // 8. ClearLocalDiskCache clears cached remote results without touching built-in 115-compound catalog
                PubChemResolver.ClearLocalDiskCache();
                Check(PubChemResolver.ResolveNameToSmilesOffline(unlistedName) == null, "ClearLocalDiskCache evicted cached remote name");
                Check(PubChemResolver.ResolveSmilesToCasOffline(unlistedSmiles) == null, "ClearLocalDiskCache evicted cached remote SMILES->CAS");
                Check(PubChemResolver.ResolveCasToNameOffline(unlistedCas) == null, "ClearLocalDiskCache evicted cached remote CAS->Name");
                Check(PubChemResolver.ResolveNameToCasOffline(unlistedName) == null, "ClearLocalDiskCache evicted cached remote Name->CAS");
                Check(PubChemResolver.ResolveNameToSmilesOffline("Aspirin") == "CC(=O)Oc1ccccc1C(=O)O", "Built-in catalog intact after ClearLocalDiskCache");
                Check(PubChemResolver.ResolveCasToNameOffline("50-78-2") == "Aspirin", "Built-in CAS catalog intact after ClearLocalDiskCache");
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
            "=NAME2SMILES(B5)",
            "=SMILES2NAME(C5)",
            "=CAS2SMILES(A2)",
            "=SMILES2CAS(B2)",
            "=CAS2NAME(A2)",
            "=NAME2CAS(C2)",
            "=SMILES2IMG(NAME2SMILES(A2))",
            "=SMILES2IMG(CAS2SMILES(A2))",
            "=SMILES2IMG(NAME2SMILES(\"Aspirin\"), \"bg=white\")",
            "=SMILES2IMG.FLOAT(NAME2SMILES(A2))",
            "=SMILES2IMG.FLOAT(CAS2SMILES(A2))",
            "=@_xll.SMILES2IMG.FLOAT(_xll.NAME2SMILES(A2))",
            "=@_xll.SMILES2IMG(_xll.CAS2SMILES(A2))",
            "=IFERROR(NAME2SMILES(A2), \"Pending\")",
            "=IF(A2<>\"\", SMILES2NAME(A2), \"\")"
        ];
        foreach (var f in shouldMatch)
            Check(ExcelFormulaRewriter.IsNameLookupFormula(f), $"IsNameLookupFormula MUST match: {f}");

        string[] shouldNotMatch =
        [
            "",
            "NAME2SMILES(A2)",
            "CAS2SMILES(A2)",
            "=NAME2IMG(A2)",
            "=NAME2IMG.FLOAT(A2)",
            "=CAS2IMG(A2)",
            "=CAS2IMG.FLOAT(A2)",
            "=SMILES2IMG(A2)",
            "=SMILES2MW(A2)",
            "=INCHI2SMILES(A2)",
            "=INCHI2NAME(D5)",
            "=INCHI2IMG(A2)",
            "=KET2NAME(E5)",
            "=SUM(A1:A10)",
            "=IF(A1=\"NAME2SMILES(\", 1, 2)",
            "=IF(A1=\"CAS2SMILES(\", 1, 2)",
            "='NAME2SMILES(1)'!A1",
            "='CAS2SMILES(1)'!A1"
        ];
        foreach (var f in shouldNotMatch)
            Check(!ExcelFormulaRewriter.IsNameLookupFormula(f), $"IsNameLookupFormula MUST NOT match: {f}");

        Check(ExcelStructureManager.ExcelErrorNaComCode == -2146826246,
            $"ExcelErrorNaComCode must equal xlErrNA (-2146826246), got {ExcelStructureManager.ExcelErrorNaComCode}");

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
                var unlistedInfo = MoleculeRenderer.TryGetMoleculeInfo(unlistedSmiles)!;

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
                    var casRow = grid.Rows.Cast<DataGridViewRow>().Single(row => Equals(row.Cells[1].Value, "CAS Number"));
                    Check(casRow.Tag is (string _, string casPayload) && casPayload == "", "Offline CAS miss has no copy payload");
                }
                var aspirin = MoleculePropertyCalculator.TryGetMoleculeInfo("CC(=O)Oc1ccccc1C(=O)O")!;
                using (var dlgAspirin = new MoleculeInfoDialog(aspirin))
                {
                    var grid = FindControl<DataGridView>(dlgAspirin)!;
                    var casRow = grid.Rows.Cast<DataGridViewRow>().Single(row => Equals(row.Cells[1].Value, "CAS Number"));
                    Check(casRow.Tag is (string _, string aspirinCas) && aspirinCas == "50-78-2", "Molecule Info exposes the local CAS copy action");
                }
                var enriched = CompoundInfoResolver.AttachIdentifiers(aspirin);
                Check(aspirin.CasNumber == "" && enriched.FormatJson().Contains("\"casNumber\": \"50-78-2\""),
                    "Enrichment preserves cached descriptors and serializes CAS in the dialog summary");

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
                PubChemResolver.HttpSendOverride = (_, _) =>
                    Task.FromResult(new HttpResponseMessage(HttpStatusCode.NotFound));
                var missingCas = MoleculeActionHelper.ResolveCasForCopy(unlistedInfo, null);
                Check(missingCas.Cas == null && missingCas.Warning == "No CAS Registry Number found for the selected structure.",
                    "CAS copy explains a confirmed lookup with no CAS result");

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

                // 3. Network -> UI dependency inversion: WarningNotificationSink receives both warning types
                string? capturedTitle = null;
                string? capturedMessage = null;
                int? capturedDuration = null;
                NetworkPolicyManager.WarningNotificationSink = (t, m, d) =>
                {
                    capturedTitle = t;
                    capturedMessage = m;
                    capturedDuration = d;
                };
                NetworkPolicyManager.SuppressToastForTest = false;
                NetworkPolicyManager.ResetToastCooldownForTest();
                NetworkPolicyManager.NotifyFormulaLookupBlocked("SMILES2NAME", unlistedSmiles);
                Check(capturedTitle == "Online Lookup: OFF" &&
                      !string.IsNullOrEmpty(capturedMessage) &&
                      capturedMessage!.Contains(unlistedSmiles) &&
                      capturedDuration == null,
                    $"WarningNotificationSink received blocked formula warning (title={capturedTitle}, duration={capturedDuration})");

                capturedTitle = null;
                capturedMessage = null;
                capturedDuration = null;
                NetworkPolicyManager.ActivateDocument("sink-test.xlsx", "sink-test.xlsx", storedOnlineState: true, forceReplaceState: true, showOpenToastIfOnline: true);
                Check(capturedTitle == "Online Lookup: ON (This File)" &&
                      !string.IsNullOrEmpty(capturedMessage) &&
                      capturedMessage!.Contains("sink-test.xlsx") &&
                      capturedDuration == 4500,
                    $"WarningNotificationSink received open-file online warning (title={capturedTitle}, duration={capturedDuration})");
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

public sealed class FakeCustomXmlPart
{
    private readonly List<FakeCustomXmlPart> _owner;
    public string NamespaceUri { get; }
    public string XML { get; }

    public FakeCustomXmlPart(List<FakeCustomXmlPart> owner, string namespaceUri, string xml)
    {
        _owner = owner;
        NamespaceUri = namespaceUri;
        XML = xml;
    }

    public void Delete() => _owner.Remove(this);
}

public sealed class FakeCustomXmlPartsCollection
{
    private readonly List<FakeCustomXmlPart> _items;
    private readonly List<FakeCustomXmlPart> _backing;

    public FakeCustomXmlPartsCollection(List<FakeCustomXmlPart> items, List<FakeCustomXmlPart> backing)
    {
        _items = items;
        _backing = backing;
    }

    public int Count => _items.Count;
    public object Item(int oneBasedIndex) => _items[oneBasedIndex - 1];

    public FakeCustomXmlPartsCollection SelectByNamespace(string ns)
    {
        var matched = new List<FakeCustomXmlPart>();
        foreach (var p in _backing)
        {
            if (string.Equals(p.NamespaceUri, ns, StringComparison.Ordinal))
                matched.Add(p);
        }
        return new FakeCustomXmlPartsCollection(matched, _backing);
    }

    public void Add(string xml)
    {
        var xdoc = System.Xml.Linq.XDocument.Parse(xml);
        var ns = xdoc.Root?.Name.NamespaceName ?? "";
        _backing.Add(new FakeCustomXmlPart(_backing, ns, xml));
    }
}

public sealed class FakeOfficeDocument
{
    private readonly List<FakeCustomXmlPart> _parts = new();
    public FakeCustomXmlPartsCollection CustomXMLParts => new(_parts, _parts);
    public int PolicyPartCount => CustomXMLParts.SelectByNamespace(NetworkPolicyManager.CustomXmlNamespace).Count;
}
