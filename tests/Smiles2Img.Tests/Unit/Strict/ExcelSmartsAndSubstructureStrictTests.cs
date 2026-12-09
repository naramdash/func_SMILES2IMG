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
/// Functional Unit 4: Daylight SMARTS 4.x Substructure Search (=SMILES.MATCH, =INCHI.MATCH, =KET.MATCH),
/// Medicinal Chemistry Functional-Group / Structural-Alert Matrix, Cross-Notation Parity,
/// Substructure Highlighting (hl:&lt;SMARTS&gt;), and Error Guardrails.
/// </summary>
internal static class ExcelSmartsAndSubstructureStrictTests
{
    public static void RunAll()
    {
        int cases = 0;
        var byName = CuratedCompounds.ToDictionary(c => c.Name, c => c.Smiles, StringComparer.Ordinal);

        // 1. Medicinal chemistry functional group & PAINS/alert SMARTS matrix (positive & negative real-drug controls)
        (string Group, string Smarts, string[] MustMatch, string[] MustNotMatch)[] fgMatrix =
        [
            ("Carboxylic acid", "[CX3](=O)[OX2H1]",
                ["Aspirin", "(S)-Ibuprofen", "(S)-Naproxen", "Diclofenac", "Indomethacin", "Atorvastatin", "Penicillin G", "Amoxicillin", "Ciprofloxacin", "Glycine", "Acetic Acid", "Benzoic Acid", "Citric Acid", "TFA"],
                ["Caffeine", "Paracetamol", "Ethyl Acetate", "Acetone", "Benzene", "Nicotine", "Dopamine", "Lidocaine", "Warfarin", "Diazepam"]),

            ("Carboxylic ester", "[#6][CX3](=O)[OX2H0][#6]",
                ["Aspirin", "Ethyl Acetate", "Acetylcholine", "Paclitaxel", "L-Ascorbic Acid", "Artemisinin"],
                ["(S)-Ibuprofen", "Paracetamol", "Caffeine", "Acetic Acid", "Benzoic Acid", "Diethyl Ether", "Acetone", "Nicotine"]),

            ("Amide / N-acyl (any C(=O)-N/n)", "[CX3](=O)[#7X3]",
                ["Paracetamol", "DMF", "Urea", "Lidocaine", "Penicillin G", "Amoxicillin", "Atorvastatin", "Bortezomib", "Indomethacin", "Diazepam", "L-Asparagine", "L-Glutamine", "Paclitaxel", "Cyclosporine A"],
                ["Aspirin", "(S)-Ibuprofen", "Aniline", "Pyridine", "Acetonitrile", "Dopamine", "Benzene", "Ethanol", "Nicotine"]),

            ("Secondary amide", "[CX3](=O)[NX3H1][#6]",
                ["Paracetamol", "Lidocaine", "Penicillin G", "Amoxicillin", "Atorvastatin", "Bortezomib", "Paclitaxel", "Cyclosporine A"],
                ["DMF", "Caffeine", "Urea", "Aspirin", "Aniline", "Diazepam", "L-Asparagine"]),

            ("Beta-lactam 4-ring", "O=C1CCN1",
                ["Penicillin G", "Amoxicillin"],
                ["Paracetamol", "Caffeine", "Lidocaine", "L-Proline", "Diazepam", "Ciprofloxacin", "Aspirin"]),

            ("Sulfonamide", "[SX4](=O)(=O)[NX3]",
                ["Sulfamethoxazole", "Celecoxib"],
                ["DMSO", "Penicillin G", "Amoxicillin", "Thiophene", "L-Cysteine", "L-Methionine", "Aspirin"]),

            ("Phenol (Ar-OH)", "[OX2H1]c1ccccc1",
                ["Phenol", "Paracetamol", "Salicylic Acid", "Dopamine", "Serotonin", "Epinephrine", "Norepinephrine", "Amoxicillin", "Morphine", "L-Tyrosine", "Vanillin"],
                ["Ethanol", "Methanol", "Isopropanol", "Aspirin", "Benzoic Acid", "Cholesterol", "L-Serine", "Benzene", "D-Glucose"]),

            ("Catechol (o-diphenol)", "[OX2H1]c1ccccc1[OX2H1]",
                ["Dopamine", "Epinephrine", "Norepinephrine"],
                ["Phenol", "Paracetamol", "Salicylic Acid", "Vanillin", "L-Tyrosine", "Serotonin", "Aspirin"]),

            ("Primary amine (aliphatic)", "[NX3H2;!$(NC=O);!$(Nc);!$(NS=O)]",
                ["Glycine", "L-Alanine", "L-Lysine", "Dopamine", "Serotonin", "Norepinephrine", "GABA", "Histamine", "Amoxicillin"],
                ["Aniline", "Paracetamol", "Caffeine", "Triethylamine", "Epinephrine", "Urea", "L-Proline", "Sulfamethoxazole"]),

            ("Aniline (Ar-NH2)", "[NX3H2]c1ccccc1",
                ["Aniline", "Sulfamethoxazole"],
                ["Paracetamol", "Pyridine", "Indole", "Dopamine", "Glycine", "Diclofenac", "Trimethoprim"]),

            ("Aliphatic alcohol", "[CX4][OX2H1]",
                ["Methanol", "Ethanol", "Isopropanol", "L-Serine", "L-Threonine", "D-Glucose", "L-Ascorbic Acid", "Cholesterol", "Atorvastatin", "Epinephrine", "Morphine", "Codeine", "Citric Acid", "(S)-Lactic Acid", "Paclitaxel"],
                ["Phenol", "Salicylic Acid", "Acetic Acid", "Diethyl Ether", "Acetone", "Aspirin", "Caffeine"]),

            ("Phenyl ring", "c1ccccc1",
                ["Benzene", "Toluene", "Aspirin", "Paracetamol", "(S)-Ibuprofen", "(S)-Naproxen", "Diclofenac", "Atorvastatin", "Biphenyl", "L-Phenylalanine", "L-Tyrosine", "L-Tryptophan"],
                ["Pyridine", "Caffeine", "Cyclohexane", "Thiophene", "Furan", "Pyrrole", "Adenine", "Cholesterol", "Artemisinin", "D-Glucose"]),

            ("Pyridine ring", "c1ccncc1",
                ["Pyridine", "Nicotine", "Quinoline", "Isoquinoline"],
                ["Benzene", "Pyrimidine", "Pyrazine", "Pyrrole", "Indole", "Caffeine", "Aspirin", "Imidazole"]),

            ("Indole scaffold", "c1ccc2[nH]ccc2c1",
                ["Indole", "L-Tryptophan", "Serotonin"],
                ["Pyrrole", "Benzene", "Quinoline", "Caffeine", "Adenine", "Indomethacin", "Histamine"]),

            ("Imidazole ring", "c1c[nH]cn1",
                ["Imidazole", "Histamine", "L-Histidine", "Adenine", "Guanine", "Theophylline"],
                ["Pyrazole", "Pyrrole", "Pyridine", "Oxazole", "Thiazole", "Benzene", "Uracil"]),

            ("Aryl fluoride", "[F]c1ccccc1",
                ["Atorvastatin", "Ciprofloxacin"],
                ["TFA", "Celecoxib", "Fluoxetine", "Aspirin", "Diclofenac", "Benzene"]),

            ("Trifluoromethyl (-CF3)", "[CX4](F)(F)F",
                ["TFA", "Celecoxib", "Fluoxetine"],
                ["Atorvastatin", "Ciprofloxacin", "Chloroform", "Dichloromethane", "Aspirin"]),

            ("Aryl chloride", "[Cl]c1ccccc1",
                ["Diclofenac", "Indomethacin", "Diazepam"],
                ["Dichloromethane", "Chloroform", "Sodium Chloride", "Metformin HCl", "Aspirin"]),

            ("Boronic acid", "[BX3]([OX2H1])[OX2H1]",
                ["Bortezomib"],
                ["Aspirin", "Glyphosate", "Phosphoric Acid", "Trimethylsilanol", "Caffeine"]),

            ("Phosphate / Phosphonate P=O", "[PX4](=O)(O)O",
                ["Glyphosate", "Phosphoric Acid", "ATP"],
                ["Bortezomib", "Sulfamethoxazole", "DMSO", "Aspirin", "Caffeine"]),

            ("Peroxide (-O-O-)", "[OX2][OX2]",
                ["Artemisinin"],
                ["Aspirin", "D-Glucose", "THF", "Diethyl Ether", "Water", "Citric Acid"]),

            ("Azide (-N=N+=N-)", "[NX2]=[NX2+]=[NX1-]",
                ["Zidovudine"],
                ["Adenine", "Caffeine", "Metformin", "Acetonitrile", "Nitroglycerin"]),

            ("Cyclopropyl 3-ring", "C1CC1",
                ["Cyclopropane", "Ciprofloxacin"],
                ["Cyclohexane", "THF", "Adamantane", "Benzene", "L-Proline"]),

            ("Thiol (-SH)", "[SX2H1]",
                ["L-Cysteine"],
                ["L-Methionine", "Thiophene", "DMSO", "Penicillin G", "Sulfamethoxazole"]),

            ("Nitro / Nitrate group", "[$([NX3](=O)=O),$([NX3+](=O)[O-])]",
                ["Nitroglycerin"],
                ["Aspirin", "Caffeine", "Paracetamol", "Aniline", "Acetonitrile"]),

            ("Nitrile (-C#N)", "[CX2]#[NX1]",
                ["Acetonitrile"],
                ["Pyridine", "Aniline", "Urea", "Metformin", "Caffeine"]),

            ("Aldehyde (-CH=O)", "[CX3H1](=O)[#6]",
                ["Vanillin"],
                ["Acetone", "Aspirin", "Benzoic Acid", "DMF", "Formic Acid", "Ethyl Acetate"]),

            ("Ether (-C-O-C-)", "[OD2]([#6;!$(C=O)])[#6;!$(C=O)]",
                ["Diethyl Ether", "THF", "(S)-Naproxen", "Codeine", "Vanillin", "Trimethoprim", "Fluoxetine", "Indomethacin"],
                ["Ethanol", "Acetone", "Acetic Acid", "Benzene", "Phenol", "Aspirin"])
        ];

        foreach (var (group, smarts, posList, negList) in fgMatrix)
        {
            foreach (var name in posList)
            {
                var res = Functions.SmilesMatch(byName[name], smarts);
                Check(Equals(res, true), $"SMARTS '{group}' ({smarts}) MUST match {name}, got {res}");
                cases++;
            }
            foreach (var name in negList)
            {
                var res = Functions.SmilesMatch(byName[name], smarts);
                Check(Equals(res, false), $"SMARTS '{group}' ({smarts}) must NOT match {name}, got {res}");
                cases++;
            }
        }

        // 2. Daylight SMARTS 4.x primitive & logical operator checks (28 cases)
        (string Target, string Smarts, bool Expected, string Desc)[] primitiveChecks =
        [
            ("c1ccccc1", "[a]", true, "aromatic atom in benzene"),
            ("C1CCCCC1", "[a]", false, "no aromatic atom in cyclohexane"),
            ("C1CCCCC1", "[A]", true, "aliphatic atom in cyclohexane"),
            ("c1ccccc1", "[r6]", true, "6-membered ring in benzene"),
            ("c1ccoc1", "[r5]", true, "5-membered ring in furan"),
            ("c1ccoc1", "[r6]", false, "no 6-ring in furan"),
            ("C1CC1", "[r3]", true, "3-membered ring in cyclopropane"),
            ("c1ccc2ccccc2c1", "[R2]", true, "ring-fusion atom in 2 rings in naphthalene"),
            ("c1ccccc1", "[R2]", false, "no R2 atom in monocyclic benzene"),
            ("CCCC", "[R0]", true, "acyclic atoms in butane"),
            ("CC(C)(C)C", "[CX4D4]", true, "quaternary sp3 carbon in neopentane"),
            ("CCC", "[CX4D4]", false, "no quaternary carbon in propane"),
            ("C#C", "C#C", true, "alkyne triple bond"),
            ("C=C", "C#C", false, "alkene is not alkyne"),
            ("C=C", "C=C", true, "alkene double bond"),
            ("CC", "C=C", false, "alkane is not alkene"),
            ("[Na+].[Cl-]", "[+1]", true, "positive charge +1"),
            ("[Na+].[Cl-]", "[-1]", true, "negative charge -1"),
            ("CCO", "[+1]", false, "neutral ethanol has no +1"),
            ("CC(=O)O", "[#7,#8]", true, "logical OR N or O"),
            ("CCCCCC", "[#7,#8]", false, "hexane has no N or O"),
            ("c1ccncc1", "[!#6;!#1]", true, "heteroatom in pyridine"),
            ("CCCCCC", "[!#6;!#1]", false, "no heteroatom in hexane"),
            ("CC(=O)Oc1ccccc1C(=O)O", "c1ccccc1", true, "ring bond match in Aspirin"),
            ("CC(=O)Nc1ccc(O)cc1", "[c;H1]", true, "aromatic CH in Paracetamol"),
            ("c1cc(F)c(F)c(F)c1", "[#6;a](F)", true, "fluorinated aromatic C"),
            ("O=C(O)CC(=O)O", "[CX3](=O)[OX2H1]", true, "malonic acid matches COOH"),
            ("CC(=O)C", "[#6][CX3](=O)[#6]", true, "ketone carbon-carbonyl-carbon"),
            (byName["Indomethacin"], "[CX3](=O)[NX3]", false, "aliphatic N does NOT match aromatic indole-N in Indomethacin"),
            (byName["Indomethacin"], "[CX3](=O)[#7X3]", true, "atomic-number #7 matches aromatic N-acylindole in Indomethacin")
        ];
        foreach (var (target, smarts, exp, desc) in primitiveChecks)
        {
            Check(Equals(Functions.SmilesMatch(target, smarts), exp), $"Primitive SMARTS ({desc}): {target} vs {smarts}");
            cases++;
        }

        // 3. 3-Way Cross-Notation Parity: SMILES.MATCH == INCHI.MATCH == KET.MATCH (30 * 2 = 60 cases)
        (string Name, string Smarts, bool Expected)[] parityPairs =
        [
            ("Aspirin", "c1ccccc1", true),
            ("Aspirin", "[CX3](=O)[OX2H1]", true),
            ("Aspirin", "[NX3]", false),
            ("Caffeine", "[#7;a]", true),
            ("Caffeine", "[OX2H1]", false),
            ("Paracetamol", "[OX2H1]c1ccccc1", true),
            ("(S)-Ibuprofen", "[CX3](=O)[OX2H1]", true),
            ("(S)-Naproxen", "c1ccc2ccccc2c1", true),
            ("Diclofenac", "[Cl]c1ccccc1", true),
            ("Celecoxib", "[SX4](=O)(=O)[NX3]", true),
            ("Penicillin G", "O=C1CCN1", true),
            ("Amoxicillin", "O=C1CCN1", true),
            ("Sulfamethoxazole", "[SX4](=O)(=O)[NX3]", true),
            ("Atorvastatin", "[F]c1ccccc1", true),
            ("Bortezomib", "[BX3](O)O", true),
            ("Artemisinin", "[OX2][OX2]", true),
            ("Cholesterol", "[CX4][OX2H1]", true),
            ("Cholesterol", "[a]", false),
            ("L-Cysteine", "[SX2H1]", true),
            ("L-Tryptophan", "c1ccc2[nH]ccc2c1", true),
            ("L-Tyrosine", "[OX2H1]c1ccccc1", true),
            ("L-Histidine", "c1c[nH]cn1", true),
            ("Imidazole", "c1c[nH]cn1", true),
            ("Adenine", "[#6]1~[#7]~[#6]~[#7]~[#6]2~[#7]~[#6]~[#7]~[#6]~1~2", true),
            ("Glyphosate", "[PX4](=O)(O)O", true),
            ("Thiophene", "c1ccsc1", true),
            ("Pyridine", "c1ccncc1", true),
            ("Benzene", "c1ccncc1", false),
            ("Ethanol", "[CX4][OX2H1]", true),
            ("Acetone", "[#6][CX3](=O)[#6]", true),
            ("TFA", "[CX4](F)(F)F", true)
        ];
        foreach (var (name, smarts, exp) in parityPairs)
        {
            var sm = byName[name];
            var inchi = MoleculeRenderer.TryConvertToInchi(sm)!;
            var ket = MoleculeRenderer.TryConvertToKet(sm)!;
            Check(Equals(Functions.SmilesMatch(sm, smarts), exp), $"Parity SMILES.MATCH {name} vs {smarts}");
            Check(Equals(Functions.InchiMatch(inchi, smarts), exp), $"Parity INCHI.MATCH {name} vs {smarts}");
            Check(MoleculeRenderer.IsSubstructureMatch(ket, smarts) == exp, $"Parity Core KET SMARTS {name} vs {smarts}");
            cases += 2;
        }

        // 4. Substructure Highlighting pixel-diff proof (matched vs non-matched SMARTS) (10 cases)
        (string Name, string MatchSmarts, string NonMatchSmarts)[] hlChecks =
        [
            ("Aspirin", "c1ccccc1", "[SX4](=O)(=O)"),
            ("Caffeine", "c1c[nH0]cn1", "c1ccccc1"),
            ("Paracetamol", "[OX2H1]c1ccccc1", "[CX3](=O)[OX2H1]"),
            ("Penicillin G", "O=C1CCN1", "[BX3](O)O"),
            ("Sulfamethoxazole", "[SX4](=O)(=O)[NX3]", "[OX2][OX2]")
        ];
        foreach (var (name, mSmarts, nmSmarts) in hlChecks)
        {
            var sm = byName[name];
            var basePng = MoleculeRenderer.Render(sm, RenderOptions.Parse("white", "bw", null));
            var hitPng = MoleculeRenderer.Render(sm, RenderOptions.Parse("white", $"bw hl:{mSmarts}", null));
            var missPng = MoleculeRenderer.Render(sm, RenderOptions.Parse("white", $"bw hl:{nmSmarts}", null));
            Check(!basePng.SequenceEqual(hitPng), $"Highlight hit MUST alter PNG for {name} ({mSmarts})");
            Check(basePng.SequenceEqual(missPng), $"Highlight miss MUST NOT alter PNG for {name} ({nmSmarts})");
            cases += 2;
        }

        // 5. Invalid target, invalid SMARTS, reaction target, wrong-format guardrails -> #VALUE! (24 cases)
        (string Target, string Query)[] badMatchCalls =
        [
            ("", "c1ccccc1"),
            ("CCO", ""),
            ("   ", "CCO"),
            ("CCO", "   "),
            ("c1ccccc", "c1ccccc1"),
            ("C(C)(C)(C)(C)C", "C"),
            ("CC(=O)O.OCC>>CC(=O)OCC.O", "CCO"),
            ("CCO", "[INVALID_SMARTS"),
            ("CCO", "((("),
            ("CCO", "[Qq]")
        ];
        foreach (var (t, q) in badMatchCalls)
        {
            Check(Equals(Functions.SmilesMatch(t, q), ExcelError.ExcelErrorValue), $"SMILES.MATCH('{t}','{q}') -> #VALUE!");
            cases++;
        }
        foreach (var wrong in new[] { "CCO", "Aspirin", "", "CC(=O)O.OCC>>CC(=O)OCC.O" })
        {
            Check(Equals(Functions.InchiMatch(wrong, "C"), ExcelError.ExcelErrorValue), $"INCHI.MATCH('{wrong}') -> #VALUE!");
            cases++;
        }
        foreach (var nonSmiles in new[] { MoleculeRenderer.TryConvertToInchi("CCO")!, MoleculeRenderer.TryConvertToKet("CCO")!, MoleculeRenderer.TryConvertToCdxml("CCO")! })
        {
            Check(Equals(Functions.SmilesMatch(nonSmiles, "C"), ExcelError.ExcelErrorValue), "SMILES.MATCH rejects non-SMILES -> #VALUE!");
            cases++;
        }

        PassStrictUnitSuite("Strict Unit 4: SMARTS Substructure Search & Highlighting", cases, 300);
    }
}
