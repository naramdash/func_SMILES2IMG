using System;
using System.Collections.Concurrent;
using System.Linq;
using System.Threading.Tasks;
using ExcelDna.Integration;
using Smiles2Img;
using static Smiles2Img.Tests.TestAssert;
using Smiles2Img.Rendering;
using Smiles2Img.Excel.Formulas;

namespace Smiles2Img.Tests.Unit;

internal static class RdkitEngineUnitTests
{
    public static void RunAll()
    {
        RunVersionAndCapabilitiesTests();
        RunStereoAwareSmartsAndKetBridgeTests();
        RunBufferResizeAndStrictSanitizationTests();
        RunHighConcurrencyThreadSafetyStressTest();
    }

    private static void RunVersionAndCapabilitiesTests()
    {
        NativeRdkit.EnsureInitialized();
        Check(NativeRdkit.RdkitVersion.StartsWith("2026.09.", StringComparison.Ordinal),
            $"NativeRdkit.RdkitVersion expected 2026.09.x, got '{NativeRdkit.RdkitVersion}'");
        Check(NativeRdkit.InchiVersion.StartsWith("1.07.", StringComparison.Ordinal),
            $"NativeRdkit.InchiVersion expected 1.07.x, got '{NativeRdkit.InchiVersion}'");

        // Lazy InChI: scalar analysis populates descriptors cleanly without blocking InChI access
        var info = MoleculeRenderer.TryGetMoleculeInfo("CC(=O)Oc1ccccc1C(=O)O", resolvePubChem: false)!;
        Check(info.Formula == "C9H8O4", "RDKit lazy MoleculeInfo Formula == C9H8O4");
        Check(Math.Abs(info.LogP - 1.31) < 0.01, $"RDKit Aspirin LogP == 1.31, got {info.LogP}");
        Check(info.InChIKey == "BSYNRYMUTXBXSQ-UHFFFAOYSA-N", $"RDKit lazy InChIKey resolved: {info.InChIKey}");
        Check(info.InChI.StartsWith("InChI=1S/C9H8O4/", StringComparison.Ordinal), $"RDKit lazy InChI resolved: {info.InChI}");

        // RDKit extended SMARTS Z (aliphatic heteroatom neighbors) / z (any heteroatom neighbors) primitives
        Check(Equals(Functions.SmilesMatch("CCO", "[Z1]"), true), "RDKit SMARTS [Z1] matches ethanol C with 1 aliphatic O neighbor");
        Check(Equals(Functions.SmilesMatch("c1ccncc1", "[Z1]"), false), "RDKit SMARTS [Z1] returns false on pyridine (aromatic N only)");
        Check(Equals(Functions.SmilesMatch("c1ccncc1", "[z1]"), true), "RDKit SMARTS [z1] matches pyridine ring carbon adjacent to aromatic N");
        Check(Equals(Functions.SmilesMatch("c1ccccc1", "[z1]"), false), "RDKit SMARTS [z1] returns false on pure hydrocarbon benzene");

        PassSuite("Unit: Native RDKit Clang Engine Version, Lazy InChI & Daylight SMARTS Primitives");
    }

    private static void RunStereoAwareSmartsAndKetBridgeTests()
    {
        // E/Z alkene stereochemistry matching (previously broken in Indigo SMARTS)
        Check(Equals(Functions.SmilesMatch("F/C=C/F", "F/C=C/F"), true), "SMILES.MATCH trans-DFE matches trans query");
        Check(Equals(Functions.SmilesMatch(@"F/C=C\F", "F/C=C/F"), false), "SMILES.MATCH cis-DFE rejects trans query");
        Check(Equals(Functions.SmilesMatch(@"F/C=C\F", @"F/C=C\F"), true), "SMILES.MATCH cis-DFE matches cis query");
        Check(Equals(Functions.SmilesMatch("F/C=C/F", @"F/C=C\F"), false), "SMILES.MATCH trans-DFE rejects cis query");

        // Tetrahedral R/S stereochemistry matching
        const string lAla = "C[C@H](N)C(=O)O";
        const string dAla = "C[C@@H](N)C(=O)O";
        Check(Equals(Functions.SmilesMatch(lAla, lAla), true), "SMILES.MATCH L-Alanine matches L-Alanine stereo query");
        Check(Equals(Functions.SmilesMatch(dAla, lAla), false), "SMILES.MATCH D-Alanine rejects L-Alanine stereo query");
        Check(Equals(Functions.SmilesMatch(dAla, dAla), true), "SMILES.MATCH D-Alanine matches D-Alanine stereo query");

        // KET -> Molblock -> RDKit core bridge preserves BOTH tetrahedral R/S AND E/Z stereochemistry (Word/PowerPoint canvas support)!
        var lAlaKet = MoleculeRenderer.TryConvertToKet(lAla)!;
        var dAlaKet = MoleculeRenderer.TryConvertToKet(dAla)!;
        Check(MoleculeRenderer.IsSubstructureMatch(lAlaKet, lAla) == true, "Core KET->RDKit L-Alanine KET preserves (S) chirality");
        Check(MoleculeRenderer.IsSubstructureMatch(dAlaKet, lAla) == false, "Core KET->RDKit D-Alanine KET rejects (S) chirality query");
        Check(Equals(MoleculeRenderer.TryConvertToInchiKey(lAlaKet), Functions.SmilesInchiKey(lAla)), "Core KET->RDKit preserves L-Alanine stereo InChIKey");
        Check(Equals(MoleculeRenderer.TryConvertToInchiKey(dAlaKet), Functions.SmilesInchiKey(dAla)), "Core KET->RDKit preserves D-Alanine stereo InChIKey");

        var fumaricKet = MoleculeRenderer.TryConvertToKet(@"O=C(O)/C=C/C(=O)O")!;
        var maleicKet = MoleculeRenderer.TryConvertToKet(@"O=C(O)\C=C/C(=O)O")!;
        Check(MoleculeRenderer.IsSubstructureMatch(fumaricKet, @"O=C(O)/C=C/C(=O)O") == true, "Core KET->RDKit Fumaric Acid (E) KET preserves E geometry");
        Check(MoleculeRenderer.IsSubstructureMatch(maleicKet, @"O=C(O)/C=C/C(=O)O") == false, "Core KET->RDKit Maleic Acid (Z) KET rejects E geometry");
        Check(Equals(MoleculeRenderer.TryConvertToInchiKey(fumaricKet), "VZCYOOQTPOCHFL-OWOJBTEDSA-N"), "Core KET->RDKit Fumaric Acid (E) exact stereo InChIKey");
        Check(Equals(MoleculeRenderer.TryConvertToInchiKey(maleicKet), "VZCYOOQTPOCHFL-UPHRSURJSA-N"), "Core KET->RDKit Maleic Acid (Z) exact stereo InChIKey");

        PassSuite("Unit: RDKit Stereo-Aware SMARTS (R/S & E/Z) & Lossless KET->MolBlock->RDKit Bridge");
    }

    private static void RunBufferResizeAndStrictSanitizationTests()
    {
        // Strict aromatic Kekulization sanitization (previously silently accepted by Indigo)
        foreach (var badArom in new[] { "c1cccc1", "c1ccnc1", "CCO trailing_garbage" })
        {
            Check(Equals(Functions.SmilesMW(badArom), ExcelError.ExcelErrorNA), $"RDKit rejects invalid '{badArom}' -> #N/A");
            Check(Equals(Functions.SmilesMatch(badArom, "C"), ExcelError.ExcelErrorValue), $"RDKit SMILES.MATCH rejects '{badArom}' -> #VALUE!");
        }

        // Dynamic buffer resize test (>1200-char polypeptide SMILES exceeding initial 1024-byte buffer)
        var longPeptide = "N" + string.Concat(Enumerable.Repeat("[C@@H](Cc1ccccc1)C(=O)N", 65)) + "C(=O)O";
        Check(longPeptide.Length > 1400, $"Test polypeptide length > 1400 ({longPeptide.Length})");
        var longInfo = MoleculeRenderer.TryGetMoleculeInfo(longPeptide, resolvePubChem: false);
        Check(longInfo != null && longInfo.Smiles.Length > 1200 && longInfo.MolecularWeight > 9000,
            $"RDKit dynamically resized UTF-8 buffer for long polypeptide (len={longInfo?.Smiles.Length}, MW={longInfo?.MolecularWeight})");

        PassSuite("Unit: RDKit Strict Sanitization & Dynamic UTF-8 Buffer Resizing");
    }

    private static void RunHighConcurrencyThreadSafetyStressTest()
    {
        string[] molecules =
        [
            "CC(=O)Oc1ccccc1C(=O)O",
            "Cn1cnc2c1c(=O)n(C)c(=O)n2C",
            "CC1([C@@H](N2[C@H](S1)[C@@H](C2=O)NC(=O)[C@@H](c3ccc(O)cc3)N)C(=O)O)C",
            "Cc1cn([C@H]2C[C@H](N=[N+]=[N-])[C@@H](CO)O2)c(=O)[nH]c1=O",
            "C[C@H](N)C(=O)O",
            "F/C=C/F",
            "C1C2CC3CC1CC(C2)C3",
            "[NH3+][Pt-2]([NH3+])(Cl)Cl"
        ];
        string[] queries =
        [
            "c1ccccc1",
            "[$([CX3](=O)[OX2H1])]",
            "[NX2]=[NX2+]=[NX1-]",
            "C[C@H](N)C(=O)O",
            "F/C=C/F"
        ];

        // Compute single-threaded reference oracle first
        var expectedMw = molecules.Select(m => Functions.SmilesMW(m)).ToArray();
        var expectedKey = molecules.Select(m => Functions.SmilesInchiKey(m)).ToArray();
        var expectedMatch = new bool[molecules.Length, queries.Length];
        for (int i = 0; i < molecules.Length; i++)
            for (int j = 0; j < queries.Length; j++)
                expectedMatch[i, j] = (bool)Functions.SmilesMatch(molecules[i], queries[j]);

        var errors = new ConcurrentBag<string>();
        Parallel.For(0, 16, new ParallelOptions { MaxDegreeOfParallelism = 16 }, worker =>
        {
            try
            {
                for (int iter = 0; iter < 50; iter++)
                {
                    int mIdx = (worker + iter) % molecules.Length;
                    int qIdx = (worker * 3 + iter) % queries.Length;
                    var smi = molecules[mIdx];

                    // Bypass MoleculeRenderer LRU cache by calling NativeRdkit directly too
                    if (!NativeRdkit.TryAnalyze(smi, NativeRdkit.FormatSmiles, out var a, out _, out _))
                        errors.Add($"Analyze failed for {smi}");
                    else if (Math.Abs(Math.Round(a.MolecularWeight, 2, MidpointRounding.AwayFromZero) - (double)expectedMw[mIdx]) > 0.01)
                        errors.Add($"MW drift on {smi}");

                    var m = NativeRdkit.TrySubstructMatch(smi, NativeRdkit.FormatSmiles, queries[qIdx], useChirality: true);
                    if (m != expectedMatch[mIdx, qIdx])
                        errors.Add($"SMARTS mismatch on {smi} vs {queries[qIdx]}");

                    if (iter % 5 == 0)
                    {
                        var ik = NativeRdkit.TryToInchiKey(smi, NativeRdkit.FormatSmiles);
                        if (!string.Equals(ik, (string)expectedKey[mIdx], StringComparison.Ordinal))
                            errors.Add($"InChIKey drift on {smi}: {ik} != {expectedKey[mIdx]}");
                    }
                }
            }
            catch (Exception ex)
            {
                errors.Add($"Worker {worker} threw {ex.GetType().Name}: {ex.Message}");
            }
        });

        Check(errors.IsEmpty, $"16-thread native RDKit/InChI stress test (0 errors expected, got {errors.Count}: {errors.FirstOrDefault()})");
        PassSuite("Unit: 16-Thread Native RDKit & InChI Concurrency Stress Test (1,760+ Native Calls)");
    }
}
