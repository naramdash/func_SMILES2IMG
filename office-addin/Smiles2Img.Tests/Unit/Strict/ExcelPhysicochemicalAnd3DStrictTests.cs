using System;
using System.Collections.Generic;
using System.Linq;
using ExcelDna.Integration;
using Smiles2Img;
using static Smiles2Img.Tests.TestAssert;
using static Smiles2Img.Tests.Unit.Strict.AuthoritativeChemistryData;
using Smiles2Img.Rendering;
using Smiles2Img.Excel.Formulas;

namespace Smiles2Img.Tests.Unit.Strict;

/// <summary>
/// Functional Unit 3: Physicochemical &amp; 3D Structural Complexity Descriptors
/// (*2LOGP, *2TPSA [N/O &amp; +S/P], *2HEAVY, *2RINGS, *2AROMATIC, *2FSP3)
/// anchored to Ertl (2000) Table 1, Wildman-Crippen (1999) laws, and exact graph theory.
/// </summary>
internal static class ExcelPhysicochemicalAnd3DStrictTests
{
    public static void RunAll()
    {
        int cases = 0;

        // 1. All 126 curated compounds: TPSA(noSP), TPSA(+SP), Heavy, Rings, Aromatic, Fsp3, LogP finite (126 * 6 = 756 cases!)
        foreach (var c in CuratedCompounds)
        {
            var tpsaNo = Functions.SmilesTpsa(c.Smiles, false);
            Check(tpsaNo is double t0 && Math.Abs(t0 - c.TpsaNoSp) <= 0.15,
                $"{c.Name}: SMILES2TPSA(false) expected {c.TpsaNoSp:F2} (Ertl 2000), got {tpsaNo}");
            cases++;

            var tpsaSp = Functions.SmilesTpsa(c.Smiles, true);
            Check(tpsaSp is double t1 && Math.Abs(t1 - c.TpsaWithSp) <= 0.15,
                $"{c.Name}: SMILES2TPSA(true) expected {c.TpsaWithSp:F2} (Ertl +S/P), got {tpsaSp}");
            cases++;

            Check(Equals(Functions.SmilesHeavy(c.Smiles), c.HeavyAtoms),
                $"{c.Name}: SMILES2HEAVY expected {c.HeavyAtoms}, got {Functions.SmilesHeavy(c.Smiles)}");
            cases++;

            Check(Equals(Functions.SmilesRings(c.Smiles), c.Rings),
                $"{c.Name}: SMILES2RINGS expected {c.Rings}, got {Functions.SmilesRings(c.Smiles)}");
            cases++;

            Check(Equals(Functions.SmilesAromatic(c.Smiles), c.AromaticRings),
                $"{c.Name}: SMILES2AROMATIC expected {c.AromaticRings}, got {Functions.SmilesAromatic(c.Smiles)}");
            cases++;

            var fsp3Obj = Functions.SmilesFsp3(c.Smiles);
            Check(fsp3Obj is double fsp3 && Math.Abs(fsp3 - c.ExpectedFsp3) <= 0.015,
                $"{c.Name}: SMILES2FSP3 expected {c.ExpectedFsp3:F2} ({c.Sp3Carbons}/{c.TotalCarbons}), got {fsp3Obj}");
            cases++;

            var logpObj = Functions.SmilesLogP(c.Smiles);
            Check(logpObj is double lp && !double.IsNaN(lp) && !double.IsInfinity(lp) && lp > -15.0 && lp < 20.0,
                $"{c.Name}: SMILES2LOGP finite numeric value, got {logpObj}");
        }

        // 2. Ertl (2000, J. Med. Chem. 43, 3714-3717) Table 1 exact fragment contribution verification (+/- 0.02 A^2)
        (string Label, string Smiles, double ErtlNoSp, double ErtlWithSp)[] ertlTable1Probes =
        [
            ("Alcohol -OH",                "CCO",                   20.23, 20.23),
            ("Ether -O-",                  "CCOCC",                  9.23,  9.23),
            ("Ketone =O",                  "CC(=O)C",               17.07, 17.07),
            ("Aldehyde =O",                "CC=O",                  17.07, 17.07),
            ("Carboxylic acid -COOH",      "CC(=O)O",               37.30, 37.30),
            ("Ester -COO-",                "CCOC(=O)C",             26.30, 26.30),
            ("Primary amine -NH2",         "CCN",                   26.02, 26.02),
            ("Secondary amine -NH-",       "CCNCC",                 12.03, 12.03),
            ("Tertiary amine -N<",         "CCN(CC)CC",              3.24,  3.24),
            ("Nitrile #N",                 "CC#N",                  23.79, 23.79),
            ("Primary amide -CONH2",       "CC(=O)N",               43.09, 43.09),
            ("Secondary amide -CONH-",     "CC(=O)NC",              29.10, 29.10),
            ("Tertiary amide -CON<",       "CN(C)C=O",              20.31, 20.31),
            ("Aromatic N (pyridine)",      "c1ccncc1",              12.89, 12.89),
            ("Aromatic NH (pyrrole)",      "c1cc[nH]c1",            15.79, 15.79),
            ("Aromatic O (furan)",         "c1ccoc1",               13.14, 13.14),
            ("Aromatic S (thiophene)",     "c1ccsc1",                0.00, 28.24),
            ("Thiol -SH",                  "CCS",                    0.00, 38.80),
            ("Thioether -S-",              "CCSC",                   0.00, 25.30),
            ("Sulfoxide -S(=O)-",          "CS(=O)C",               17.07, 36.28),
            ("Sulfone -SO2-",              "CS(=O)(=O)C",           34.14, 42.52),
            ("Sulfonamide -SO2NH2",        "CS(=O)(=O)N",           60.16, 68.54),
            ("Diol 2x(-OH)",               "OCCO",                  40.46, 40.46),
            ("Triol Glycerol 3x(-OH)",     "OCC(O)CO",              60.69, 60.69),
            ("Diketone 2x(=O)",            "CC(=O)CC(=O)C",         34.14, 34.14),
            ("Diamine 2x(-NH2)",           "NCCN",                  52.04, 52.04),
            ("Dicarboxylic acid 2x(-COOH)","OC(=O)CC(=O)O",         74.60, 74.60),
            ("Urea 2x(-NH2)+(=O)",         "NC(N)=O",               69.11, 69.11),
            ("Carbamate -OCONH-",          "CCOC(=O)NC",            38.33, 38.33),
            ("Oxirane (3-ring -O-)",       "C1CO1",                 12.53, 12.53),
            ("Aziridine (3-ring -NH-)",    "C1CN1",                 21.94, 21.94)
        ];

        foreach (var (label, sm, noSp, withSp) in ertlTable1Probes)
        {
            var v0 = (double)Functions.SmilesTpsa(sm, false);
            var v1 = (double)Functions.SmilesTpsa(sm, true);
            Check(Math.Abs(v0 - noSp) <= 0.02, $"Ertl Table 1 {label} (N/O): expected {noSp:F2}, got {v0:F2}");
            Check(Math.Abs(v1 - withSp) <= 0.02, $"Ertl Table 1 {label} (+S/P): expected {withSp:F2}, got {v1:F2}");
            cases += 2;
        }

        // 3. Strict BOOL TryParseIncludeSp Excel argument forms on Thiophene (0.00 vs 28.24) + #VALUE! on non-boolean flags
        const string thiopheneInchi = "InChI=1S/C4H4S/c1-2-4-5-3-1/h1-4H";
        object?[] falseSpArgs = [null, ExcelMissing.Value, ExcelEmpty.Value, false, 0.0, 0];
        foreach (var arg in falseSpArgs)
        {
            var v = (double)Functions.SmilesTpsa("c1ccsc1", arg);
            Check(Math.Abs(v - 0.0) <= 0.01, $"TPSA include_sp={arg ?? "null"} -> 0.00");
            var vi = (double)Functions.InchiTpsa(thiopheneInchi, arg);
            Check(Math.Abs(vi - 0.0) <= 0.01, $"INCHI2TPSA include_sp={arg ?? "null"} -> 0.00");
            cases += 2;
        }
        object?[] trueSpArgs = [true, 1.0, 1];
        foreach (var arg in trueSpArgs)
        {
            var v = (double)Functions.SmilesTpsa("c1ccsc1", arg);
            Check(Math.Abs(v - 28.24) <= 0.02, $"TPSA include_sp={arg} -> 28.24");
            var vi = (double)Functions.InchiTpsa(thiopheneInchi, arg);
            Check(Math.Abs(vi - 28.24) <= 0.02, $"INCHI2TPSA include_sp={arg} -> 28.24");
            cases += 2;
        }
        object[] invalidSpArgs =
        [
            -1.0, 2.0, 0.5, double.NaN, double.PositiveInfinity,
            "", "false", "0", "no", "rdkit", "true", "TRUE", "1", "yes", "sp", "SP", "s", "p", "pubchem", "pubchme", "all"
        ];
        foreach (var arg in invalidSpArgs)
        {
            Check(Equals(Functions.SmilesTpsa("c1ccsc1", arg), ExcelError.ExcelErrorValue),
                $"SMILES2TPSA rejects invalid include_sp='{arg}' -> #VALUE!");
            Check(Equals(Functions.InchiTpsa(thiopheneInchi, arg), ExcelError.ExcelErrorValue),
                $"INCHI2TPSA rejects invalid include_sp='{arg}' -> #VALUE!");
            cases += 2;
        }
        Check(Equals(Functions.SmilesTpsa("c1ccsc1", ExcelError.ExcelErrorDiv0), ExcelError.ExcelErrorDiv0),
            "SMILES2TPSA propagates ExcelError from include_sp");
        Check(Equals(Functions.InchiTpsa(thiopheneInchi, ExcelError.ExcelErrorDiv0), ExcelError.ExcelErrorDiv0),
            "INCHI2TPSA propagates ExcelError from include_sp");
        cases += 2;

        // 4. Wildman-Crippen (1999) LogP physical & mathematical invariants (45 cases)
        // 4a. Strictly monotonic alkane homologous series C1..C15 (CH2 increment ~ +0.39)
        double prevAlkaneLp = -999;
        for (int n = 1; n <= 15; n++)
        {
            var lp = (double)Functions.SmilesLogP(new string('C', n));
            if (n > 1)
            {
                double step = lp - prevAlkaneLp;
                Check(step > 0.30 && step < 0.50, $"Alkane C{n} LogP step expected ~0.39, got {step:F2}");
            }
            prevAlkaneLp = lp;
            cases++;
        }
        // 4b. Strictly monotonic primary alcohol series C1..C10
        double prevAlcLp = -999;
        for (int n = 1; n <= 10; n++)
        {
            var lp = (double)Functions.SmilesLogP(new string('C', n) + "O");
            if (n > 1) Check(lp > prevAlcLp, $"Alcohol C{n} LogP monotonically increasing ({prevAlcLp:F2} -> {lp:F2})");
            prevAlcLp = lp;
            cases++;
        }
        // 4c. Halogen lipophilicity ordering: Benzene < Fluorobenzene < Chlorobenzene < Bromobenzene < Iodobenzene
        {
            double lpH  = (double)Functions.SmilesLogP("c1ccccc1");
            double lpF  = (double)Functions.SmilesLogP("Fc1ccccc1");
            double lpCl = (double)Functions.SmilesLogP("Clc1ccccc1");
            double lpBr = (double)Functions.SmilesLogP("Brc1ccccc1");
            double lpI  = (double)Functions.SmilesLogP("Ic1ccccc1");
            // Exact Wildman-Crippen (1999) Table 1 aryl halide ordering: H (1.69) < F (1.83) < I (2.29) < Cl (2.34) < Br (2.45)
            Check(lpH < lpF && lpF < lpI && lpI < lpCl && lpCl < lpBr,
                $"Wildman-Crippen aryl halide ordering H({lpH}) < F({lpF}) < I({lpI}) < Cl({lpCl}) < Br({lpBr})");
            cases++;
        }
        // 4d. Permutation, Kekule, and enantiomer invariance for LogP & TPSA
        (string A, string B, string Label)[] invariancePairs =
        [
            ("CC(=O)Oc1ccccc1C(=O)O", "O=C(O)c1ccccc1OC(C)=O", "Aspirin permutation"),
            ("c1ccccc1", "C1=CC=CC=C1", "Benzene Kekule"),
            ("c1ccc2ccccc2c1", "C1=CC=C2C=CC=CC2=C1", "Naphthalene Kekule"),
            ("CC(C)Cc1ccc([C@@H](C)C(=O)O)cc1", "CC(C)Cc1ccc([C@H](C)C(=O)O)cc1", "(S)/(R)-Ibuprofen enantiomers"),
            ("C[C@H](O)C(=O)O", "C[C@@H](O)C(=O)O", "(S)/(R)-Lactic acid enantiomers"),
            ("C[C@H](N)C(=O)O", "C[C@@H](N)C(=O)O", "L/D-Alanine enantiomers")
        ];
        foreach (var (a, b, label) in invariancePairs)
        {
            Check(Equals(Functions.SmilesLogP(a), Functions.SmilesLogP(b)), $"LogP invariance: {label}");
            Check(Equals(Functions.SmilesTpsa(a), Functions.SmilesTpsa(b)), $"TPSA invariance: {label}");
            Check(Equals(Functions.SmilesFsp3(a), Functions.SmilesFsp3(b)), $"Fsp3 invariance: {label}");
            cases += 3;
        }

        // 5. Full SMILES <-> InChI parity + core KET MoleculeInfo parity across 15 diverse non-amide-tautomer compounds (15 * 14 = 210 cases)
        var parityNames = new HashSet<string>(StringComparer.Ordinal)
        {
            "Glycine", "L-Alanine", "L-Phenylalanine", "L-Tryptophan", "L-Proline",
            "Aspirin", "(S)-Ibuprofen", "Caffeine", "(S)-Naproxen", "Fluoxetine",
            "Dopamine", "Nicotine", "Ethanol", "DMSO", "Naphthalene"
        };
        var paritySelection = CuratedCompounds.Where(x => parityNames.Contains(x.Name)).ToArray();
        Check(paritySelection.Length == 15, $"Expected 15 diverse parity compounds, got {paritySelection.Length}");
        foreach (var c in paritySelection)
        {
            var inchi = MoleculeRenderer.TryConvertToInchi(c.Smiles)!;
            var ket = MoleculeRenderer.TryConvertToKet(c.Smiles)!;
            var ketInfo = MoleculeRenderer.TryGetMoleculeInfo(ket, resolvePubChem: false)!;

            Check(Equals(Functions.InchiLogP(inchi), Functions.SmilesLogP(c.Smiles)), $"{c.Name}: INCHI2LOGP parity");
            Check(Math.Abs(Math.Round(ketInfo.LogP, 2, MidpointRounding.AwayFromZero) - (double)Functions.SmilesLogP(c.Smiles)) < 0.01, $"{c.Name}: Core KET LogP parity");
            Check(Equals(Functions.InchiTpsa(inchi, false), Functions.SmilesTpsa(c.Smiles, false)), $"{c.Name}: INCHI2TPSA(F) parity");
            Check(Math.Abs(Math.Round(ketInfo.Tpsa, 2, MidpointRounding.AwayFromZero) - (double)Functions.SmilesTpsa(c.Smiles, false)) < 0.01, $"{c.Name}: Core KET TPSA(F) parity");
            Check(Equals(Functions.InchiTpsa(inchi, true), Functions.SmilesTpsa(c.Smiles, true)), $"{c.Name}: INCHI2TPSA(T) parity");
            Check(Math.Abs(Math.Round(ketInfo.TpsaWithSP, 2, MidpointRounding.AwayFromZero) - (double)Functions.SmilesTpsa(c.Smiles, true)) < 0.01, $"{c.Name}: Core KET TPSA(T) parity");
            Check(Equals(Functions.InchiHeavy(inchi), Functions.SmilesHeavy(c.Smiles)), $"{c.Name}: INCHI2HEAVY parity");
            Check(ketInfo.HeavyAtomCount == (int)Functions.SmilesHeavy(c.Smiles), $"{c.Name}: Core KET Heavy parity");
            Check(Equals(Functions.InchiRings(inchi), Functions.SmilesRings(c.Smiles)), $"{c.Name}: INCHI2RINGS parity");
            Check(ketInfo.RingCount == (int)Functions.SmilesRings(c.Smiles), $"{c.Name}: Core KET Rings parity");
            Check(Equals(Functions.InchiAromatic(inchi), Functions.SmilesAromatic(c.Smiles)), $"{c.Name}: INCHI2AROMATIC parity");
            Check(ketInfo.AromaticRingCount == (int)Functions.SmilesAromatic(c.Smiles), $"{c.Name}: Core KET Aromatic parity");
            Check(Equals(Functions.InchiFsp3(inchi), Functions.SmilesFsp3(c.Smiles)), $"{c.Name}: INCHI2FSP3 parity");
            Check(Math.Abs(Math.Round(ketInfo.Fsp3, 2, MidpointRounding.AwayFromZero) - (double)Functions.SmilesFsp3(c.Smiles)) < 0.01, $"{c.Name}: Core KET Fsp3 parity");
            cases += 14;
        }
        // 5b. Mobile-H amide tautomer check (L-Asparagine): Core KET preserves exact bond orders (1:1 LogP/TPSA),
        // while Standard InChI=1S preserves heavy/rings/aromatic/Fsp3 topology exactly.
        {
            var asn = CuratedCompounds.First(x => x.Name == "L-Asparagine");
            var asnInchi = MoleculeRenderer.TryConvertToInchi(asn.Smiles)!;
            var asnKet = MoleculeRenderer.TryConvertToKet(asn.Smiles)!;
            var asnKetInfo = MoleculeRenderer.TryGetMoleculeInfo(asnKet, resolvePubChem: false)!;
            Check(Math.Abs(Math.Round(asnKetInfo.LogP, 2, MidpointRounding.AwayFromZero) - (double)Functions.SmilesLogP(asn.Smiles)) < 0.01, "L-Asparagine: Core KET LogP exact parity");
            Check(Math.Abs(Math.Round(asnKetInfo.Tpsa, 2, MidpointRounding.AwayFromZero) - (double)Functions.SmilesTpsa(asn.Smiles, false)) < 0.01, "L-Asparagine: Core KET TPSA(F) exact parity");
            Check(Math.Abs(Math.Round(asnKetInfo.TpsaWithSP, 2, MidpointRounding.AwayFromZero) - (double)Functions.SmilesTpsa(asn.Smiles, true)) < 0.01, "L-Asparagine: Core KET TPSA(T) exact parity");
            Check(Equals(Functions.InchiHeavy(asnInchi), Functions.SmilesHeavy(asn.Smiles)), "L-Asparagine: INCHI2HEAVY parity");
            Check(Equals(Functions.InchiRings(asnInchi), Functions.SmilesRings(asn.Smiles)), "L-Asparagine: INCHI2RINGS parity");
            Check(Equals(Functions.InchiAromatic(asnInchi), Functions.SmilesAromatic(asn.Smiles)), "L-Asparagine: INCHI2AROMATIC parity");
            Check(Equals(Functions.InchiFsp3(asnInchi), Functions.SmilesFsp3(asn.Smiles)), "L-Asparagine: INCHI2FSP3 parity");
            cases += 7;
        }

        // 6. Query / Reaction / Wrong-Format Guardrails (24 cases)
        foreach (var bad in new[] { "*c1ccccc1", "CC(=O)O.OCC>>CC(=O)OCC.O" })
        {
            Check(Equals(Functions.SmilesLogP(bad), ExcelError.ExcelErrorNA), $"SMILES2LOGP('{bad}') -> #N/A");
            Check(Equals(Functions.SmilesTpsa(bad), ExcelError.ExcelErrorNA), $"SMILES2TPSA('{bad}') -> #N/A");
            Check(Equals(Functions.SmilesHeavy(bad), ExcelError.ExcelErrorNA), $"SMILES2HEAVY('{bad}') -> #N/A");
            Check(Equals(Functions.SmilesRings(bad), ExcelError.ExcelErrorNA), $"SMILES2RINGS('{bad}') -> #N/A");
            Check(Equals(Functions.SmilesAromatic(bad), ExcelError.ExcelErrorNA), $"SMILES2AROMATIC('{bad}') -> #N/A");
            Check(Equals(Functions.SmilesFsp3(bad), ExcelError.ExcelErrorNA), $"SMILES2FSP3('{bad}') -> #N/A");
            cases += 6;
        }
        foreach (var wrong in new[] { "CCO", "" })
        {
            Check(Equals(Functions.InchiLogP(wrong), ExcelError.ExcelErrorValue), $"INCHI2LOGP('{wrong}') -> #VALUE!");
            Check(Equals(Functions.InchiTpsa(wrong), ExcelError.ExcelErrorValue), $"INCHI2TPSA('{wrong}') -> #VALUE!");
            Check(Equals(Functions.InchiHeavy(wrong), ExcelError.ExcelErrorValue), $"INCHI2HEAVY('{wrong}') -> #VALUE!");
            Check(Equals(Functions.InchiRings(wrong), ExcelError.ExcelErrorValue), $"INCHI2RINGS('{wrong}') -> #VALUE!");
            Check(Equals(Functions.InchiAromatic(wrong), ExcelError.ExcelErrorValue), $"INCHI2AROMATIC('{wrong}') -> #VALUE!");
            Check(Equals(Functions.InchiFsp3(wrong), ExcelError.ExcelErrorValue), $"INCHI2FSP3('{wrong}') -> #VALUE!");
            cases += 6;
        }
        foreach (var nonSmiles in new[] { MoleculeRenderer.TryConvertToInchi("CCO")!, MoleculeRenderer.TryConvertToKet("CCO")!, MoleculeRenderer.TryConvertToCdxml("CCO")! })
        {
            Check(Equals(Functions.SmilesLogP(nonSmiles), ExcelError.ExcelErrorValue), "SMILES2LOGP rejects non-SMILES -> #VALUE!");
            Check(Equals(Functions.SmilesTpsa(nonSmiles), ExcelError.ExcelErrorValue), "SMILES2TPSA rejects non-SMILES -> #VALUE!");
            Check(Equals(Functions.SmilesHeavy(nonSmiles), ExcelError.ExcelErrorValue), "SMILES2HEAVY rejects non-SMILES -> #VALUE!");
            Check(Equals(Functions.SmilesRings(nonSmiles), ExcelError.ExcelErrorValue), "SMILES2RINGS rejects non-SMILES -> #VALUE!");
            Check(Equals(Functions.SmilesAromatic(nonSmiles), ExcelError.ExcelErrorValue), "SMILES2AROMATIC rejects non-SMILES -> #VALUE!");
            Check(Equals(Functions.SmilesFsp3(nonSmiles), ExcelError.ExcelErrorValue), "SMILES2FSP3 rejects non-SMILES -> #VALUE!");
            cases += 6;
        }

        PassStrictUnitSuite("Strict Unit 3: Physicochemical & 3D Complexity (Ertl 2000 & Crippen 1999)", cases, 300);
    }
}
