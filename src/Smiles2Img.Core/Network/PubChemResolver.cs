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
using Smiles2Img.Rendering;

namespace Smiles2Img.Network;

/// <summary>
/// Queries PubChem and RCSB PDB REST APIs to resolve compound names, IUPAC names,
/// and macromolecular titles, with a unified bidirectional offline catalog,
/// single-flight HTTP deduplication, and debounced atomic persistent disk caching.
/// </summary>
public static class PubChemResolver
{
    private const int NegativeCacheLimit = 2048;
    private const int DiskCacheEntryLimit = 10000;
    private const int PdbCacheLimit = 2048;
    private const int DiskFlushDebounceMs = 1500;
    private const string SmilesCacheFileName = "pubchem_cache_v2.json";
    private const string NameCacheFileName = "pubchem_name2smiles_cache_v2.json";
    private const string DiskMutexName = @"Local\func_SMILES2IMG_PubChemCacheMutex";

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
    private static readonly ConcurrentDictionary<string, (string Title, double? WeightKDa, long SavedUtcTicks)> PdbCache = new(StringComparer.OrdinalIgnoreCase);
    private static readonly ConcurrentDictionary<string, long> FailedPdbLookupUtcTicks = new(StringComparer.OrdinalIgnoreCase);

    // Single-flight deduplication prevents duplicate concurrent HTTP requests for identical keys.
    private static readonly ConcurrentDictionary<string, Lazy<Task<(string CompoundName, string IupacName)>>> InFlightSmiles = new(StringComparer.Ordinal);
    private static readonly ConcurrentDictionary<string, Lazy<Task<string?>>> InFlightNames = new(StringComparer.OrdinalIgnoreCase);
    private static readonly ConcurrentDictionary<string, Lazy<Task<(string Title, double? WeightKDa)>>> InFlightPdb = new(StringComparer.OrdinalIgnoreCase);

    [ThreadStatic]
    private static JavaScriptSerializer? _threadSerializer;
    private static JavaScriptSerializer Serializer => _threadSerializer ??= new JavaScriptSerializer { MaxJsonLength = int.MaxValue };

    private static readonly HttpClient SharedHttpClient;
    private static readonly object FileLock = new();
    private static readonly Timer FlushTimer;
    private static volatile bool _cacheLoaded;
    private static volatile bool _nameCacheLoaded;
    private static volatile bool _smilesCacheDirty;
    private static volatile bool _nameCacheDirty;

    private static readonly Regex CasFormatPattern = new(@"^[1-9]\d{1,6}-\d{2}-\d$", RegexOptions.Compiled);
    private static readonly Regex AnyNumericTripletPattern = new(@"^\d+-\d+-\d+$", RegexOptions.Compiled);

    private readonly struct CatalogEntry
    {
        public string Smiles { get; }
        public string CommonName { get; }
        public string IupacName { get; }
        public string? Cas { get; }
        public string[] Aliases { get; }
        public string[] AltSmiles { get; }

        public CatalogEntry(string smiles, string commonName, string iupacName, string? cas = null, string[]? aliases = null, string[]? altSmiles = null)
        {
            Smiles = smiles;
            CommonName = commonName;
            IupacName = iupacName;
            Cas = cas;
            Aliases = aliases ?? Array.Empty<string>();
            AltSmiles = altSmiles ?? Array.Empty<string>();
        }
    }

    // Single source of truth for offline bidirectional compound lookup (SMILES <-> Common Name / IUPAC / Alias / CAS).
    private static readonly CatalogEntry[] OfflineCatalog =
    [
        // ================= Common Drugs & Bioactives =================
        new("CC(=O)Oc1ccccc1C(=O)O", "Aspirin", "2-acetyloxybenzoic acid", "50-78-2",
            ["acetylsalicylic acid", "2-acetoxybenzoic acid"], ["CC(=O)Oc1ccccc1C(O)=O"]),
        new("Cn1cnc2c1c(=O)n(C)c(=O)n2C", "Caffeine", "1,3,7-trimethylpurine-2,6-dione", "58-08-2",
            null, ["C[n]1c(=O)c2c([n]c[n]2C)[n](C)c1=O"]),
        new("Cn1c2[nH]cnc2c(=O)n(C)c1=O", "Theophylline", "1,3-dimethyl-7H-purine-2,6-dione", "58-55-9"),
        new("Cn1cnc2c1c(=O)[nH]c(=O)n2C", "Theobromine", "3,7-dimethylpurine-2,6-dione", "83-67-0"),
        new("CC(=O)Nc1ccc(O)cc1", "Acetaminophen", "N-(4-hydroxyphenyl)acetamide", "103-90-2",
            ["paracetamol", "tylenol"]),
        new("CC(C)Cc1ccc(C(C)C(=O)O)cc1", "Ibuprofen", "2-[4-(2-methylpropyl)phenyl]propanoic acid", "15687-27-1",
            null, ["CC(C)Cc1ccc(cc1)C(C)C(O)=O"]),
        new("COc1ccc2cc([C@H](C)C(=O)O)ccc2c1", "Naproxen", "(2S)-2-(6-methoxynaphthalen-2-yl)propanoic acid", "22204-53-1",
            ["(S)-naproxen"], ["COc1cc2ccc(cc2cc1)[C@H](C)C(O)=O"]),
        new("O=C(O)Cc1ccccc1Nc1c(Cl)cccc1Cl", "Diclofenac", "2-[2-(2,6-dichloroanilino)phenyl]acetic acid", "15307-86-5"),
        new("COc1ccc2c(c1)c(CC(=O)O)c(C)n2C(=O)c1ccc(Cl)cc1", "Indomethacin", "2-[1-(4-chlorobenzoyl)-5-methoxy-2-methylindol-3-yl]acetic acid", "53-86-1"),
        new("Cc1ccc(-c2cc(C(F)(F)F)nn2-c2ccc(S(N)(=O)=O)cc2)cc1", "Celecoxib", "4-[5-(4-methylphenyl)-3-(trifluoromethyl)pyrazol-1-yl]benzenesulfonamide", "169590-42-5"),
        new("CC1([C@@H](N2[C@H](S1)[C@@H](C2=O)NC(=O)Cc3ccccc3)C(=O)O)C", "Penicillin G", "(2S,5R,6R)-3,3-dimethyl-7-oxo-6-[(2-phenylacetyl)amino]-4-thia-1-azabicyclo[3.2.0]heptane-2-carboxylic acid", "61-33-6",
            ["benzylpenicillin"]),
        new("CC1([C@@H](N2[C@H](S1)[C@@H](C2=O)NC(=O)[C@@H](c3ccc(O)cc3)N)C(=O)O)C", "Amoxicillin", "(2S,5R,6R)-6-[[(2R)-2-amino-2-(4-hydroxyphenyl)acetyl]amino]-3,3-dimethyl-7-oxo-4-thia-1-azabicyclo[3.2.0]heptane-2-carboxylic acid", "26787-78-0"),
        new("O=C(O)c1cn(C2CC2)c2cc(N3CCNCC3)c(F)cc2c1=O", "Ciprofloxacin", "1-cyclopropyl-6-fluoro-4-oxo-7-piperazin-1-ylquinoline-3-carboxylic acid", "85721-33-1"),
        new("Cc1cc(NS(=O)(=O)c2ccc(N)cc2)no1", "Sulfamethoxazole", "4-amino-N-(5-methyl-1,2-oxazol-3-yl)benzenesulfonamide", "723-46-6"),
        new("COc1cc(Cc2cnc(N)nc2N)cc(OC)c1OC", "Trimethoprim", "5-[(3,4,5-trimethoxyphenyl)methyl]pyrimidine-2,4-diamine", "738-70-5"),
        new("C[C@@H]1CC[C@H]2[C@@H](C)C(=O)O[C@@H]3O[C@@]4(C)CC[C@@H]1[C@]23OO4", "Artemisinin", "(1R,4S,5R,8S,9R,12S,13R)-1,5,9-trimethyl-11,14,15,16-tetraoxatetracyclo[10.3.1.04,13.08,13]hexadecan-10-one", "63968-64-9"),
        new("CC1=C2[C@@]([C@]([C@H]([C@@H]3[C@]4([C@H](OC4)C[C@@H]([C@]3(C(=O)[C@@H]2OC(=O)C)C)O)OC(=O)C)OC(=O)c5ccccc5)(C[C@@H]1OC(=O)[C@H](O)[C@@H](NC(=O)c6ccccc6)c7ccccc7)O)(C)C", "Paclitaxel", "paclitaxel", "33069-62-4",
            ["taxol"]),
        new("CN1CCC[C@H]1c2cccnc2", "Nicotine", "3-[(2S)-1-methylpyrrolidin-2-yl]pyridine", "54-11-5"),
        new("NCCc1ccc(O)c(O)c1", "Dopamine", "4-(2-aminoethyl)benzene-1,2-diol", "51-61-6",
            null, ["NCCc1cc(O)c(O)cc1"]),
        new("NCCc1c[nH]c2ccc(O)cc12", "Serotonin", "3-(2-aminoethyl)-1H-indol-5-ol", "50-67-9",
            null, ["NCCc1c[nH]c2ccc(O)cc21"]),
        new("CNC[C@H](O)c1ccc(O)c(O)c1", "Epinephrine", "4-[(1R)-1-hydroxy-2-(methylamino)ethyl]benzene-1,2-diol", "51-43-4",
            ["adrenaline"], ["CNC[C@H](O)c1cc(O)c(O)cc1"]),
        new("NC[C@H](O)c1ccc(O)c(O)c1", "Norepinephrine", "4-[(1R)-2-amino-1-hydroxyethyl]benzene-1,2-diol", "51-41-2",
            ["noradrenaline"]),
        new("NCCCC(=O)O", "GABA", "4-aminobutanoic acid", "56-12-2",
            ["gamma-aminobutyric acid"]),
        new("NCCc1c[nH]cn1", "Histamine", "2-(1H-imidazol-5-yl)ethanamine", "51-45-6"),
        new("CN(C)C(=N)NC(=N)N", "Metformin", "3-(diaminomethylidene)-1,1-dimethylguanidine", "657-24-9"),
        new("CC(C)c1c(C(=O)Nc2ccccc2)c(c(n1CC[C@@H](C[C@@H](CC(=O)O)O)O)c3ccc(F)cc3)c4ccccc4", "Atorvastatin", "(3R,5R)-7-[2-(4-fluorophenyl)-3-phenyl-4-(phenylcarbamoyl)-5-propan-2-ylpyrrol-1-yl]-3,5-dihydroxyheptanoic acid", "134523-00-5"),
        new("CC(=O)CC(c1ccccc1)c1c(O)c2ccccc2oc1=O", "Warfarin", "4-hydroxy-3-(3-oxo-1-phenylbutyl)chromen-2-one", "81-81-2"),
        new("CNCCC(Oc1ccc(C(F)(F)F)cc1)c1ccccc1", "Fluoxetine", "N-methyl-3-phenyl-3-[4-(trifluoromethyl)phenoxy]propan-1-amine", "54910-89-3",
            ["prozac"]),
        new("CN1C(=O)CN=C(c2ccccc2)c2cc(Cl)ccc21", "Diazepam", "7-chloro-1-methyl-5-phenyl-3H-1,4-benzodiazepin-2-one", "439-14-5",
            ["valium"]),
        new("CCN(CC)CC(=O)Nc1c(C)cccc1C", "Lidocaine", "2-(diethylamino)-N-(2,6-dimethylphenyl)acetamide", "137-58-6"),
        new("CN1CC[C@]23[C@@H]4Oc5c3c(C[C@@H]1[C@@H]2C=C[C@@H]4O)ccc5O", "Morphine", "(4R,4aR,7S,7aR,12bS)-3-methyl-2,4,4a,7,7a,13-hexahydro-1H-4,12-methanobenzofuro[3,2-e]isoquinoline-7,9-diol", "57-27-2"),
        new("COc1ccc2c3c1O[C@H]1[C@@H](O)C=C[C@H]4[C@@H](C2)N(C)CC[C@]314", "Codeine", "(4R,4aR,7S,7aR,12bS)-9-methoxy-3-methyl-2,4,4a,7,7a,13-hexahydro-1H-4,12-methanobenzofuro[3,2-e]isoquinolin-7-ol", "76-57-3"),
        new("C[C@H](CCCC(C)C)[C@H]1CC[C@@H]2[C@@]1(CC[C@H]3[C@H]2CC=C4[C@@]3(CC[C@@H](C4)O)C)C", "Cholesterol", "(3S,8S,9S,10R,13R,14S,17R)-10,13-dimethyl-17-[(2R)-6-methylheptan-2-yl]-2,3,4,7,8,9,11,12,14,15,16,17-dodecahydro-1H-cyclopenta[a]phenanthren-3-ol", "57-88-5"),
        new("CC(C)C[C@H](NC(=O)[C@H](Cc1ccccc1)NC(=O)c1cnccn1)B(O)O", "Bortezomib", "[(1R)-3-methyl-1-[[(2S)-3-phenyl-2-(pyrazine-2-carbonylamino)propanoyl]amino]butyl]boronic acid", "179324-69-7"),
        new("Cc1cn([C@H]2C[C@H](N=[N+]=[N-])[C@@H](CO)O2)c(=O)[nH]c1=O", "Zidovudine", "1-[(2R,4S,5S)-4-azido-5-(hydroxymethyl)oxolan-2-yl]-5-methylpyrimidine-2,4-dione", "30516-87-1",
            ["azt"]),

        // ================= Solvents, Acids & Laboratory Reagents =================
        new("O", "Water", "oxidane", "7732-18-5"),
        new("CCO", "Ethanol", "ethanol", "64-17-5", ["ethyl alcohol"], ["OCC"]),
        new("CO", "Methanol", "methanol", "67-56-1", ["methyl alcohol"], ["OC"]),
        new("CC(C)O", "Isopropanol", "propan-2-ol", "67-63-0", ["2-propanol", "ipa"]),
        new("CC(=O)C", "Acetone", "propan-2-one", "67-64-1", ["propanone"], ["CC(C)=O"]),
        new("CC(=O)O", "Acetic Acid", "acetic acid", "64-19-7", ["ethanoic acid"], ["CC(O)=O"]),
        new("C(=O)O", "Formic Acid", "formic acid", "64-18-6", null, ["OC=O"]),
        new("OC(=O)C(F)(F)F", "Trifluoroacetic Acid", "2,2,2-trifluoroacetic acid", "76-05-1", ["tfa"]),
        new("c1ccccc1", "Benzene", "benzene", "71-43-2"),
        new("Cc1ccccc1", "Toluene", "toluene", "108-88-3"),
        new("Oc1ccccc1", "Phenol", "phenol", "108-95-2"),
        new("Nc1ccccc1", "Aniline", "aniline", "62-53-3"),
        new("OC(=O)c1ccccc1", "Benzoic Acid", "benzoic acid", "65-85-0"),
        new("Oc1ccccc1C(=O)O", "Salicylic Acid", "2-hydroxybenzoic acid", "69-72-7", null, ["Oc1ccccc1C(O)=O"]),
        new("c1ccncc1", "Pyridine", "pyridine", "110-86-1", null, ["c1cccc[n]1"]),
        new("C1CCOC1", "Tetrahydrofuran", "oxolane", "109-99-9", ["thf"], ["C1CCCO1"]),
        new("CS(=O)C", "Dimethyl Sulfoxide", "methylsulfinylmethane", "67-68-5", ["dmso"], ["CS(C)=O"]),
        new("CN(C)C=O", "Dimethylformamide", "N,N-dimethylformamide", "68-12-2", ["dmf"]),
        new("CC#N", "Acetonitrile", "acetonitrile", "75-05-8", ["mecn", "acn"]),
        new("ClCCl", "Dichloromethane", "dichloromethane", "75-09-2", ["dcm", "methylene chloride"]),
        new("ClC(Cl)Cl", "Chloroform", "trichloromethane", "67-66-3"),
        new("CCOC(=O)C", "Ethyl Acetate", "ethyl acetate", "141-78-6", ["etoac"], ["CCOC(C)=O"]),
        new("CCOCC", "Diethyl Ether", "ethoxyethane", "60-29-7", ["ether"]),
        new("CCCCCC", "Hexane", "hexane", "110-54-3", ["n-hexane"]),
        new("C1CCCCC1", "Cyclohexane", "cyclohexane", "110-82-7"),
        new("CCN(CC)CC", "Triethylamine", "N,N-diethylethanamine", "121-44-8", ["tea", "et3n"]),
        new("NC(N)=O", "Urea", "urea", "57-13-6"),
        new("COc1cc(C=O)ccc1O", "Vanillin", "4-hydroxy-3-methoxybenzaldehyde", "121-33-5"),
        new("OP(=O)(O)O", "Phosphoric Acid", "phosphoric acid", "7664-38-2"),
        new("OC(=O)CNCP(=O)(O)O", "Glyphosate", "2-(phosphonomethylamino)acetic acid", "1071-83-6"),

        // ================= Heterocycles & Aromatics =================
        new("c1ccoc1", "Furan", "furan", "110-00-9"),
        new("c1cc[nH]c1", "Pyrrole", "1H-pyrrole", "109-97-7"),
        new("c1ccsc1", "Thiophene", "thiophene", "110-02-1"),
        new("c1c[nH]cn1", "Imidazole", "1H-imidazole", "288-32-4"),
        new("c1cc[nH]n1", "Pyrazole", "1H-pyrazole", "288-13-1"),
        new("c1cnco1", "Oxazole", "1,3-oxazole", "288-42-6"),
        new("c1cscn1", "Thiazole", "1,3-thiazole", "288-47-1"),
        new("c1cncnc1", "Pyrimidine", "pyrimidine", "289-95-2"),
        new("c1cnccn1", "Pyrazine", "pyrazine", "290-37-9"),
        new("c1ccc2[nH]ccc2c1", "Indole", "1H-indole", "120-72-9"),
        new("c1ccc2ncccc2c1", "Quinoline", "quinoline", "91-22-5"),
        new("c1ccc2cnccc2c1", "Isoquinoline", "isoquinoline", "119-65-3"),
        new("O=c1ccc2ccccc2o1", "Coumarin", "chromen-2-one", "91-64-5"),
        new("c1ccc2ccccc2c1", "Naphthalene", "naphthalene", "91-20-3"),
        new("c1ccc2cc3ccccc3cc2c1", "Anthracene", "anthracene", "120-12-7"),
        new("c1ccc(-c2ccccc2)cc1", "Biphenyl", "1,1'-biphenyl", "92-52-4"),
        new("C1C2CC3CC1CC(C2)C3", "Adamantane", "adamantane", "281-23-2"),

        // ================= Carbohydrates, Organic Acids & Metabolites =================
        new("OC[C@H]1OC(O)[C@H](O)[C@@H](O)[C@@H]1O", "D-Glucose", "(3R,4S,5S,6R)-6-(hydroxymethyl)oxane-2,3,4,5-tetrol", "50-99-7",
            ["glucose"]),
        new("C[C@H](O)C(=O)O", "L-Lactic Acid", "(2S)-2-hydroxypropanoic acid", "50-21-5",
            ["lactic acid", "79-33-4"], ["C[C@H](O)C(O)=O"]),
        new("OC(=O)CC(O)(C(=O)O)CC(=O)O", "Citric Acid", "2-hydroxypropane-1,2,3-tricarboxylic acid", "77-92-9",
            null, ["OC(=O)C(O)(CC(O)=O)CC(O)=O"]),
        new("OC[C@H](O)[C@H]1OC(=O)C(O)=C1O", "Ascorbic Acid", "(5R)-[(1S)-1,2-dihydroxyethyl]-3,4-dihydroxyfuran-2(5H)-one", "50-81-7",
            ["vitamin c", "l-ascorbic acid"], ["O[C@@H](CO)[C@H]1OC(=O)C(O)=C1O"]),
        new(@"O=C(O)\C=C/C(=O)O", "Maleic Acid", "(Z)-but-2-enedioic acid", "110-16-7"),
        new(@"O=C(O)/C=C/C(=O)O", "Fumaric Acid", "(E)-but-2-enedioic acid", "110-17-8"),

        // ================= 20 Proteinogenic L-Amino Acids =================
        new("NCC(=O)O", "Glycine", "2-aminoacetic acid", "56-40-6", null, ["NCC(O)=O"]),
        new("C[C@H](N)C(=O)O", "Alanine", "(2S)-2-aminopropanoic acid", "56-41-7", ["l-alanine"], ["C[C@H](N)C(O)=O"]),
        new("CC(C)[C@H](N)C(=O)O", "L-Valine", "(2S)-2-amino-3-methylbutanoic acid", "72-18-4", ["valine"]),
        new("CC(C)C[C@H](N)C(=O)O", "L-Leucine", "(2S)-2-amino-4-methylpentanoic acid", "61-90-5", ["leucine"]),
        new("CC[C@H](C)[C@H](N)C(=O)O", "L-Isoleucine", "(2S,3S)-2-amino-3-methylpentanoic acid", "73-32-5", ["isoleucine"]),
        new("O=C(O)[C@@H]1CCCN1", "L-Proline", "(2S)-pyrrolidine-2-carboxylic acid", "147-85-3", ["proline"]),
        new("N[C@@H](Cc1ccccc1)C(=O)O", "L-Phenylalanine", "(2S)-2-amino-3-phenylpropanoic acid", "63-91-2", ["phenylalanine"]),
        new("N[C@@H](Cc1ccc(O)cc1)C(=O)O", "L-Tyrosine", "(2S)-2-amino-3-(4-hydroxyphenyl)propanoic acid", "60-18-4", ["tyrosine"]),
        new("N[C@@H](Cc1c[nH]c2ccccc12)C(=O)O", "L-Tryptophan", "(2S)-2-amino-3-(1H-indol-3-yl)propanoic acid", "73-22-3", ["tryptophan"]),
        new("N[C@@H](CO)C(=O)O", "L-Serine", "(2S)-2-amino-3-hydroxypropanoic acid", "56-45-1", ["serine"]),
        new("C[C@@H](O)[C@H](N)C(=O)O", "L-Threonine", "(2S,3R)-2-amino-3-hydroxybutanoic acid", "72-19-5", ["threonine"]),
        new("N[C@@H](CS)C(=O)O", "L-Cysteine", "(2R)-2-amino-3-sulfanylpropanoic acid", "52-90-4", ["cysteine"]),
        new("CSCC[C@H](N)C(=O)O", "L-Methionine", "(2S)-2-amino-4-methylsulfanylbutanoic acid", "63-68-3", ["methionine"]),
        new("NC(=O)C[C@H](N)C(=O)O", "L-Asparagine", "(2S)-2,4-diamino-4-oxobutanoic acid", "70-47-3", ["asparagine"]),
        new("NC(=O)CC[C@H](N)C(=O)O", "L-Glutamine", "(2S)-2,5-diamino-5-oxopentanoic acid", "56-85-9", ["glutamine"]),
        new("N[C@@H](CC(=O)O)C(=O)O", "L-Aspartic Acid", "(2S)-2-aminobutanedioic acid", "56-84-8", ["aspartic acid", "aspartate"]),
        new("N[C@@H](CCC(=O)O)C(=O)O", "L-Glutamic Acid", "(2S)-2-aminopentanedioic acid", "56-86-0", ["glutamic acid", "glutamate"]),
        new("NCCCC[C@H](N)C(=O)O", "L-Lysine", "(2S)-2,6-diaminohexanoic acid", "56-87-1", ["lysine"]),
        new("NC(=N)NCCC[C@H](N)C(=O)O", "L-Arginine", "(2S)-2-amino-5-(diaminomethylideneamino)pentanoic acid", "74-79-3", ["arginine"]),
        new("N[C@@H](Cc1c[nH]cn1)C(=O)O", "L-Histidine", "(2S)-2-amino-3-(1H-imidazol-5-yl)propanoic acid", "71-00-1", ["histidine"]),

        // ================= Nucleobases & Nucleosides =================
        new("Nc1ncnc2[nH]cnc12", "Adenine", "7H-purin-6-amine", "73-24-5"),
        new("Nc1nc2[nH]cnc2c(=O)[nH]1", "Guanine", "2-amino-1,7-dihydropurin-6-one", "73-40-5"),
        new("Nc1cc[nH]c(=O)n1", "Cytosine", "4-amino-1H-pyrimidin-2-one", "71-30-7"),
        new("Cc1c[nH]c(=O)[nH]c1=O", "Thymine", "5-methyl-1H-pyrimidine-2,4-dione", "65-71-4"),
        new("O=c1cc[nH]c(=O)[nH]1", "Uracil", "1H-pyrimidine-2,4-dione", "66-22-8"),
        new("Nc1ncnc2c1ncn2[C@@H]1O[C@H](CO)[C@@H](O)[C@H]1O", "Adenosine", "(2R,3R,4S,5R)-2-(6-aminopurin-9-yl)-5-(hydroxymethyl)oxolane-3,4-diol", "58-61-7"),
        new("Nc1ncnc2c1ncn2[C@@H]1O[C@H](COP(=O)(O)OP(=O)(O)OP(=O)(O)O)[C@@H](O)[C@H]1O", "ATP", "adenosine 5'-triphosphate", "56-65-5",
            ["adenosine triphosphate"])
    ];

    private static readonly Dictionary<string, (string CompoundName, string IupacName)> BuiltInSmilesToCompound;
    private static readonly Dictionary<string, string> BuiltInCommonChemicals;
    private static readonly Lazy<Dictionary<string, (string CompoundName, string IupacName)>> BuiltInCanonicalSmilesToCompound =
        new(BuildCanonicalOfflineMap, LazyThreadSafetyMode.ExecutionAndPublication);

    private static Dictionary<string, (string CompoundName, string IupacName)> BuildCanonicalOfflineMap()
    {
        var map = new Dictionary<string, (string CompoundName, string IupacName)>(OfflineCatalog.Length * 2, StringComparer.Ordinal);
        foreach (var entry in OfflineCatalog)
        {
            var pair = (entry.CommonName, entry.IupacName);
            var rawCan = MoleculeRenderer.TryConvertToSmiles(entry.Smiles);
            if (!string.IsNullOrWhiteSpace(rawCan))
                map[rawCan!] = pair;
            var aromCan = MoleculeRenderer.TryGetAromatizedCanonicalSmiles(entry.Smiles);
            if (!string.IsNullOrWhiteSpace(aromCan))
                map[aromCan!] = pair;
        }
        return map;
    }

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

        // Build both forward and reverse lookup dictionaries from the single OfflineCatalog source of truth.
        BuiltInSmilesToCompound = new Dictionary<string, (string, string)>(OfflineCatalog.Length * 2, StringComparer.Ordinal);
        BuiltInCommonChemicals = new Dictionary<string, string>(OfflineCatalog.Length * 3, StringComparer.OrdinalIgnoreCase);

        foreach (var entry in OfflineCatalog)
        {
            var pair = (entry.CommonName, entry.IupacName);
            BuiltInSmilesToCompound[entry.Smiles] = pair;
            foreach (var alt in entry.AltSmiles)
                BuiltInSmilesToCompound[alt] = pair;

            BuiltInCommonChemicals[entry.CommonName] = entry.Smiles;
            if (!string.IsNullOrWhiteSpace(entry.Cas))
                BuiltInCommonChemicals[entry.Cas!] = entry.Smiles;
            foreach (var alias in entry.Aliases)
                BuiltInCommonChemicals[alias] = entry.Smiles;
        }

        FlushTimer = new Timer(_ => FlushDirtyCaches(), null, Timeout.Infinite, Timeout.Infinite);
        AppDomain.CurrentDomain.ProcessExit += (_, _) => FlushDirtyCaches();
    }

    internal static IEnumerable<string> BuiltInNameOrCasKeys => BuiltInCommonChemicals.Keys;
    internal static IEnumerable<string> BuiltInSmilesKeys => BuiltInSmilesToCompound.Keys;

    private static bool IsNegativelyCached(ConcurrentDictionary<string, long> cache, string key)
    {
        if (cache.TryGetValue(key, out var expiresAtUtcTicks))
        {
            if (DateTime.UtcNow.Ticks < expiresAtUtcTicks)
                return true;
            cache.TryRemove(key, out _);
        }
        return false;
    }

    private static void RecordNegativeCache(ConcurrentDictionary<string, long> cache, string key, bool isTransient = false)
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
        FailedPdbLookupUtcTicks.Clear();
    }

    /// <summary>
    /// Clears all in-memory and persistent local PubChem/PDB disk caches (does not affect the built-in 104-compound catalog).
    /// </summary>
    public static void ClearLocalDiskCache()
    {
        SmilesCache.Clear();
        NameToSmilesCache.Clear();
        PdbCache.Clear();
        ClearNegativeCaches();
        _smilesCacheDirty = false;
        _nameCacheDirty = false;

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

                    foreach (var fileName in new[] { SmilesCacheFileName, NameCacheFileName })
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

    private static async Task<HttpResponseMessage> SendWithRateLimitAndRetryAsync(
        Func<HttpRequestMessage> requestFactory,
        bool usePubChemRateLimit,
        CancellationToken ct)
    {
        const int maxRetries = 2;
        for (int attempt = 0; ; attempt++)
        {
            if (usePubChemRateLimit)
                await WaitForPubChemRateSlotAsync(ct).ConfigureAwait(false);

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

    private static bool IsTransientStatus(HttpStatusCode statusCode)
    {
        int code = (int)statusCode;
        return code == 429 || code == 503 || code == 502 || code == 504 || code == 500;
    }

    private static bool IsCacheExpired(long savedUtcTicks)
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
            SaveDiskCacheAtomic(NameCacheFileName, () =>
            {
                var dict = new Dictionary<string, string[]>(Math.Min(NameToSmilesCache.Count, DiskCacheEntryLimit));
                foreach (var kvp in NameToSmilesCache)
                {
                    if (dict.Count >= DiskCacheEntryLimit) break;
                    if (!IsCacheExpired(kvp.Value.SavedUtcTicks))
                    {
                        dict[kvp.Key] =
                        [
                            kvp.Value.Smiles,
                            kvp.Value.SavedUtcTicks.ToString(CultureInfo.InvariantCulture)
                        ];
                    }
                }
                return dict;
            });
        }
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
    {
        if (_nameCacheLoaded) return;
        lock (FileLock)
        {
            if (_nameCacheLoaded) return;
            try
            {
                var dict = ReadDiskCache(NameCacheFileName);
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
                            NameToSmilesCache[kvp.Key] = (kvp.Value[0], savedTicks);
                        }
                    }
                }
            }
            catch { }
            finally
            {
                _nameCacheLoaded = true;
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

        if (BuiltInSmilesToCompound.TryGetValue(s, out var builtIn))
            return builtIn;

        if (BuiltInCanonicalSmilesToCompound.Value.TryGetValue(s, out var builtInCanonical))
            return builtInCanonical;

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
            using var resp = await SendWithRateLimitAndRetryAsync(
                () => new HttpRequestMessage(HttpMethod.Post, "https://pubchem.ncbi.nlm.nih.gov/rest/pug/compound/smiles/property/Title,IUPACName/JSON")
                {
                    Content = new StringContent("smiles=" + Uri.EscapeDataString(smiles), Encoding.UTF8, "application/x-www-form-urlencoded")
                },
                usePubChemRateLimit: true,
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
    /// Resolves cached macromolecule title and weight from local memory without performing any network call.
    /// </summary>
    public static (string Title, double? WeightKDa) ResolvePdbOffline(string? pdbId)
    {
        if (string.IsNullOrWhiteSpace(pdbId)) return ("", null);
        var id = pdbId!.Trim().ToUpperInvariant();

        if (PdbCache.TryGetValue(id, out var cached))
        {
            if (!IsCacheExpired(cached.SavedUtcTicks))
                return (cached.Title, cached.WeightKDa);
            PdbCache.TryRemove(id, out _);
        }

        return ("", null);
    }

    /// <summary>
    /// Resolves macromolecule title and molecular weight in kDa from RCSB PDB given a PDB ID.
    /// External requests are gated by NetworkPolicyManager.CanUsePubChem (default OFF).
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

        if (IsNegativelyCached(FailedPdbLookupUtcTicks, id))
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
            using var resp = await SendWithRateLimitAndRetryAsync(
                () => new HttpRequestMessage(HttpMethod.Get, url),
                usePubChemRateLimit: false,
                cts.Token).ConfigureAwait(false);

            if (!resp.IsSuccessStatusCode)
            {
                RecordNegativeCache(FailedPdbLookupUtcTicks, id, isTransient: IsTransientStatus(resp.StatusCode));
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

        RecordNegativeCache(FailedPdbLookupUtcTicks, id, isTransient: transientFailure);
        return ("", null);
    }

    internal static bool IsNumericTriplet(string? input) =>
        !string.IsNullOrWhiteSpace(input) && AnyNumericTripletPattern.IsMatch(input!.Trim());

    /// <summary>
    /// Validates a CAS Registry Number including its mathematical check digit.
    /// </summary>
    public static bool IsValidCasNumber(string? input)
    {
        if (string.IsNullOrWhiteSpace(input)) return false;
        var trimmed = input!.Trim();
        if (!CasFormatPattern.IsMatch(trimmed)) return false;

        int checkDigit = trimmed[trimmed.Length - 1] - '0';
        int sum = 0;
        int weight = 1;
        for (int i = trimmed.Length - 2; i >= 0; i--)
        {
            char ch = trimmed[i];
            if (ch == '-') continue;
            sum += (ch - '0') * weight;
            weight++;
        }
        return (sum % 10) == checkDigit;
    }

    /// <summary>
    /// Resolves a chemical name, IUPAC name, or CAS registry number using only the built-in
    /// offline catalog and local persistent disk cache without performing any network calls.
    /// </summary>
    public static string? ResolveNameToSmilesOffline(string? nameOrCas)
    {
        if (string.IsNullOrWhiteSpace(nameOrCas)) return null;
        var q = nameOrCas!.Trim();
        if (IsNumericTriplet(q) && !IsValidCasNumber(q))
            return null;

        if (BuiltInCommonChemicals.TryGetValue(q, out var builtInSmiles))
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

        // Single CAS validation pass + offline catalog/cache lookup.
        if (IsNumericTriplet(q) && !IsValidCasNumber(q))
            return null;

        if (BuiltInCommonChemicals.TryGetValue(q, out var builtInSmiles))
            return builtInSmiles;

        EnsureNameCacheLoaded();
        if (NameToSmilesCache.TryGetValue(q, out var cached))
        {
            if (!IsCacheExpired(cached.SavedUtcTicks))
                return cached.Smiles;
            NameToSmilesCache.TryRemove(q, out _);
        }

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
            using var resp = await SendWithRateLimitAndRetryAsync(
                () => new HttpRequestMessage(HttpMethod.Get, url),
                usePubChemRateLimit: true,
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
}
