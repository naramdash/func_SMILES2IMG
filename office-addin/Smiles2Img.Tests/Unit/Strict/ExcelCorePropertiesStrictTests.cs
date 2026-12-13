using System;
using System.Globalization;
using System.Linq;
using ExcelDna.Integration;
using Smiles2Img;
using static Smiles2Img.Tests.TestAssert;
using static Smiles2Img.Tests.Unit.Strict.AuthoritativeChemistryData;
using Smiles2Img.Rendering;
using Smiles2Img.Excel.Formulas;

namespace Smiles2Img.Tests.Unit.Strict;

/// <summary>
/// Functional Unit 2: Core Molecular Properties (SMILES2FORMULA, SMILES2MW, SMILES2EXACTMASS) across
/// SMILES, INCHI2SMILES bridge, and Core InChI/KET MoleculeInfo parity — anchored independently to
/// IUPAC 2021 Standard Atomic Weights and AME 2020 Monoisotopic Nuclide Masses.
/// </summary>
internal static class ExcelCorePropertiesStrictTests
{
    public static void RunAll()
    {
        int cases = 0;

        // 1. All 126 curated compounds vs independent first-principles IUPAC 2021 MW & AME 2020 Exact Mass (126 * 3 = 378 cases)
        foreach (var c in CuratedCompounds)
        {
            var (theoMw, theoMono) = ComputeTheoreticalMassFromFormula(c.HillFormula);

            var fObj = Functions.SmilesFormula(c.Smiles);
            Check(Equals(fObj, c.HillFormula), $"{c.Name}: SMILES2FORMULA expected '{c.HillFormula}', got '{fObj}'");
            cases++;

            var mwObj = Functions.SmilesMW(c.Smiles);
            Check(mwObj is double mw && Math.Abs(mw - theoMw) <= 0.04,
                $"{c.Name}: SMILES2MW expected ~{theoMw:F2} (IUPAC 2021), got {mwObj}");
            cases++;

            var emObj = Functions.SmilesExactMass(c.Smiles);
            Check(emObj is double em && Math.Abs(em - theoMono) <= 0.0010,
                $"{c.Name}: SMILES2EXACTMASS expected ~{theoMono:F4} (AME 2020), got {emObj}");
            cases++;
        }

        // 2. Full SMILES <-> INCHI2SMILES bridge + core InChI/KET MoleculeInfo parity on 35 diverse compounds (35 * 6 = 210 cases)
        foreach (var c in CuratedCompounds.Where(x => x.CheckInchiParity).Take(35))
        {
            var inchi = MoleculeRenderer.TryConvertToInchi(c.Smiles)!;
            var bridgedSmiles = (string)Functions.InchiSmiles(inchi);
            var ket = MoleculeRenderer.TryConvertToKet(c.Smiles)!;

            var sForm = Functions.SmilesFormula(c.Smiles);
            var sMw = (double)Functions.SmilesMW(c.Smiles);
            var sEm = (double)Functions.SmilesExactMass(c.Smiles);

            Check(Equals(Functions.SmilesFormula(bridgedSmiles), sForm), $"{c.Name}: SMILES2FORMULA(INCHI2SMILES) == SMILES2FORMULA");
            cases++;
            Check(Functions.SmilesMW(bridgedSmiles) is double imw && Math.Abs(imw - sMw) <= 0.01, $"{c.Name}: SMILES2MW(INCHI2SMILES) == SMILES2MW");
            cases++;
            Check(Functions.SmilesExactMass(bridgedSmiles) is double iem && Math.Abs(iem - sEm) <= 0.0005, $"{c.Name}: SMILES2EXACTMASS(INCHI2SMILES) == SMILES2EXACTMASS");
            cases++;

            var ketInfo = MoleculeRenderer.TryGetMoleculeInfo(ket)!;
            Check(ketInfo != null && Equals(ketInfo.Formula, sForm), $"{c.Name}: Core KET Formula == SMILES2FORMULA");
            cases++;
            Check(ketInfo != null && Math.Abs(Math.Round(ketInfo.MolecularWeight, 2, MidpointRounding.AwayFromZero) - sMw) <= 0.01, $"{c.Name}: Core KET MW == SMILES2MW");
            cases++;
            Check(ketInfo != null && Math.Abs(Math.Round(ketInfo.ExactMass, 4, MidpointRounding.AwayFromZero) - sEm) <= 0.0005, $"{c.Name}: Core KET ExactMass == SMILES2EXACTMASS");
            cases++;
        }

        // 3. Linear alkane homologous series C1..C20: exact CH2 step (+14.0266 avg MW, +14.01565 exact mass) (20 cases)
        double prevMw = 0, prevEm = 0;
        for (int n = 1; n <= 20; n++)
        {
            string alkane = new string('C', n);
            string expectedFormula = n == 1 ? "CH4" : $"C{n}H{2 * n + 2}";
            var (theoMw, theoMono) = ComputeTheoreticalMassFromFormula(expectedFormula);

            Check(Equals(Functions.SmilesFormula(alkane), expectedFormula), $"C{n} alkane formula");
            var mw = (double)Functions.SmilesMW(alkane);
            var em = (double)Functions.SmilesExactMass(alkane);
            Check(Math.Abs(mw - theoMw) <= 0.03, $"C{n} alkane MW");
            Check(Math.Abs(em - theoMono) <= 0.0010, $"C{n} alkane ExactMass");
            if (n > 1)
            {
                Check(Math.Abs((mw - prevMw) - 14.027) <= 0.02, $"C{n} CH2 MW delta");
                Check(Math.Abs((em - prevEm) - 14.01565) <= 0.0003, $"C{n} CH2 ExactMass delta");
            }
            prevMw = mw;
            prevEm = em;
            cases++;
        }

        // 4. Isotopologue exact mass deltas against AME 2020 nuclide physics (15 cases)
        double dH = Mass2H - AmeMonoisotopicMasses["H"];
        double dC = Mass13C - AmeMonoisotopicMasses["C"];
        double dN = Mass15N - AmeMonoisotopicMasses["N"];
        double dO = Mass18O - AmeMonoisotopicMasses["O"];
        double dF = Mass18F - AmeMonoisotopicMasses["F"];
        double dCl = Mass37Cl - AmeMonoisotopicMasses["Cl"];
        double dBr = Mass81Br - AmeMonoisotopicMasses["Br"];

        (string Label, string BaseSmiles, string IsoSmiles, double ExpectedExactDelta, string ExpectedFoldedFormula)[] isoCases =
        [
            ("D2O",               "O",       "[2H]O[2H]",                               2 * dH, "H2O"),
            ("HDO",               "O",       "[2H]O",                                   1 * dH, "H2O"),
            ("CDCl3",             "ClC(Cl)Cl", "[2H]C(Cl)(Cl)Cl",                       1 * dH, "CHCl3"),
            ("CD3OD",             "CO",      "[2H]C([2H])([2H])O[2H]",                  4 * dH, "CH4O"),
            ("DMSO-d6",           "CS(=O)C", "[2H]C([2H])([2H])S(=O)C([2H])([2H])[2H]", 6 * dH, "C2H6OS"),
            ("Benzene-d6",        "c1ccccc1", "[2H]c1c([2H])c([2H])c([2H])c([2H])c1[2H]", 6 * dH, "C6H6"),
            ("[13C]-Ethanol",     "CCO",     "[13CH3]CO",                               1 * dC, "C2H6O"),
            ("[13C2]-AceticAcid", "CC(=O)O", "[13CH3][13C](=O)O",                       2 * dC, "C2H4O2"),
            ("[13C6]-Benzene",    "c1ccccc1", "[13cH]1[13cH][13cH][13cH][13cH][13cH]1", 6 * dC, "C6H6"),
            ("[15N]-Aniline",     "Nc1ccccc1", "[15NH2]c1ccccc1",                       1 * dN, "C6H7N"),
            ("[15N2]-Urea",       "NC(N)=O", "[15NH2]C([15NH2])=O",                     2 * dN, "CH4N2O"),
            ("[18O]-Water",       "O",       "[18OH2]",                                 1 * dO, "H2O"),
            ("[18F]-Fluorobenzene", "Fc1ccccc1", "[18F]c1ccccc1",                       1 * dF, "C6H5F"),
            ("[37Cl]-Chlorobenzene", "Clc1ccccc1", "[37Cl]c1ccccc1",                    1 * dCl, "C6H5Cl"),
            ("[81Br]-Bromobenzene", "Brc1ccccc1", "[81Br]c1ccccc1",                     1 * dBr, "C6H5Br")
        ];

        foreach (var (label, baseSm, isoSm, delta, foldedFormula) in isoCases)
        {
            var baseEm = (double)Functions.SmilesExactMass(baseSm);
            var isoEm = (double)Functions.SmilesExactMass(isoSm);
            Check(Math.Abs((isoEm - baseEm) - delta) <= 0.0010,
                $"Isotope {label}: expected exact delta {delta:F5}, got {(isoEm - baseEm):F5}");
            Check(Equals(Functions.SmilesFormula(isoSm), foldedFormula),
                $"Isotope {label}: Hill formula folds isotopes to '{foldedFormula}', got '{Functions.SmilesFormula(isoSm)}'");
            cases++;
        }

        // 5. Strict Guardrails: Queries, Reactions, Empty, Bad Syntax, Strict InChI/KET format checks (36 cases)
        string[] naInputs = ["*c1ccccc1", "[*]CC(=O)O", "CC(=O)O.OCC>>CC(=O)OCC.O", "CC(=O)O.OCC>[H+]>CC(=O)OCC.O", "c1ccccc", "C(C)(C)(C)(C)C"];
        foreach (var na in naInputs)
        {
            Check(Equals(Functions.SmilesFormula(na), ExcelError.ExcelErrorNA), $"SMILES2FORMULA('{na}') -> #N/A");
            Check(Equals(Functions.SmilesMW(na), ExcelError.ExcelErrorNA), $"SMILES2MW('{na}') -> #N/A");
            Check(Equals(Functions.SmilesExactMass(na), ExcelError.ExcelErrorNA), $"SMILES2EXACTMASS('{na}') -> #N/A");
            cases += 3;
        }

        string[] nonInchi = ["CCO", "Aspirin", "CC(=O)Oc1ccccc1C(=O)O", "", "   "];
        foreach (var wrong in nonInchi)
        {
            Check(Equals(Functions.InchiSmiles(wrong), ExcelError.ExcelErrorValue), $"INCHI2SMILES('{wrong}') -> #VALUE!");
            Check(Equals(Functions.InchiKey(wrong), ExcelError.ExcelErrorValue), $"INCHI2INCHIKEY('{wrong}') -> #VALUE!");
            cases += 2;
        }
        var sampleInchi = MoleculeRenderer.TryConvertToInchi("CCO")!;
        var sampleKet = MoleculeRenderer.TryConvertToKet("CCO")!;
        var sampleCdxml = MoleculeRenderer.TryConvertToCdxml("CCO")!;
        foreach (var nonSmiles in new[] { sampleInchi, sampleKet, sampleCdxml, "", "   " })
        {
            Check(Equals(Functions.SmilesFormula(nonSmiles), ExcelError.ExcelErrorValue), "SMILES2FORMULA rejects non-SMILES -> #VALUE!");
            Check(Equals(Functions.SmilesMW(nonSmiles), ExcelError.ExcelErrorValue), "SMILES2MW rejects non-SMILES -> #VALUE!");
            Check(Equals(Functions.SmilesExactMass(nonSmiles), ExcelError.ExcelErrorValue), "SMILES2EXACTMASS rejects non-SMILES -> #VALUE!");
            cases += 3;
        }

        PassStrictUnitSuite("Strict Unit 2: Core Molecular Properties (IUPAC 2021 & AME 2020)", cases, 300);
    }
}
