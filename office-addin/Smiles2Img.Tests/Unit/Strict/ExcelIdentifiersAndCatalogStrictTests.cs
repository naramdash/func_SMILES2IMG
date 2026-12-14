using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using ExcelDna.Integration;
using Smiles2Img;
using static Smiles2Img.Tests.TestAssert;
using static Smiles2Img.Tests.Unit.Strict.AuthoritativeChemistryData;
using Smiles2Img.Rendering;
using Smiles2Img.Network;
using Smiles2Img.Excel.Formulas;

namespace Smiles2Img.Tests.Unit.Strict;

/// <summary>
/// Functional Unit 5: Identifier Conversions (SMILES2INCHI, SMILES2INCHIKEY, INCHI2SMILES, INCHI2INCHIKEY, NAME2SMILES),
/// IUPAC Standard InChI 1.07.3 / InChIKey 27-char Specification, Stereoisomer Block Laws,
/// Built-In Offline Catalog (all 115+ entries), and ACS CAS Registry Number Checksum Mathematics.
/// </summary>
internal static class ExcelIdentifiersAndCatalogStrictTests
{
    private static readonly Regex InchiKeyRegex = new(@"^[A-Z]{14}-[A-Z]{10}-[A-Z]$", RegexOptions.Compiled);

    public static void RunAll()
    {
        int cases = 0;

        // 1. All 126 curated compounds: Standard InChI 1S + 27-char InChIKey format + authoritative PubChem InChIKey match
        foreach (var c in CuratedCompounds)
        {
            var inchi = Functions.SmilesInchi(c.Smiles) as string;
            var key = Functions.SmilesInchiKey(c.Smiles) as string;
            Check(!string.IsNullOrWhiteSpace(inchi) && inchi!.StartsWith("InChI=1S/", StringComparison.Ordinal),
                $"{c.Name}: SMILES2INCHI valid 1S string, got '{inchi}'");
            Check(!string.IsNullOrWhiteSpace(key) && InchiKeyRegex.IsMatch(key!),
                $"{c.Name}: SMILES2INCHIKEY valid 27-char format, got '{key}'");
            if (c.InchiKey != null)
            {
                Check(key == c.InchiKey, $"{c.Name}: InChIKey expected '{c.InchiKey}' (PubChem), got '{key}'");
            }
            cases++;
        }

        // 2. Permutation & Kekule Invariance: 25 alternative SMILES pairs -> identical InChI & InChIKey (25 cases)
        (string A, string B, string Label)[] permPairs =
        [
            ("CCO", "OCC", "Ethanol"),
            ("CO", "OC", "Methanol"),
            ("CC(=O)C", "CC(C)=O", "Acetone"),
            ("CC(=O)O", "OC(C)=O", "Acetic acid"),
            ("C(=O)O", "OC=O", "Formic acid"),
            ("c1ccccc1", "C1=CC=CC=C1", "Benzene Kekule"),
            ("Cc1ccccc1", "c1ccc(C)cc1", "Toluene"),
            ("Oc1ccccc1", "c1ccc(O)cc1", "Phenol"),
            ("Nc1ccccc1", "c1ccc(N)cc1", "Aniline"),
            ("CC(=O)Oc1ccccc1C(=O)O", "O=C(O)c1ccccc1OC(C)=O", "Aspirin"),
            ("Cn1cnc2c1c(=O)n(C)c(=O)n2C", "CN1C=NC2=C1C(=O)N(C)C(=O)N2C", "Caffeine Kekule"),
            ("CC(=O)Nc1ccc(O)cc1", "Oc1ccc(NC(C)=O)cc1", "Paracetamol"),
            ("c1ccncc1", "C1=CC=NC=C1", "Pyridine Kekule"),
            ("c1ccoc1", "C1=COC=C1", "Furan Kekule"),
            ("c1ccsc1", "C1=CSC=C1", "Thiophene Kekule"),
            ("c1cc[nH]c1", "C1=CNC=C1", "Pyrrole Kekule"),
            ("c1ccc2ccccc2c1", "C1=CC=C2C=CC=CC2=C1", "Naphthalene Kekule"),
            ("c1ccc2[nH]ccc2c1", "C1=CC=C2NC=CC2=C1", "Indole Kekule"),
            ("CS(=O)C", "CS(C)=O", "DMSO"),
            ("CCOC(=O)C", "CC(=O)OCC", "Ethyl acetate"),
            ("NCC(=O)O", "OC(=O)CN", "Glycine"),
            ("OC(=O)c1ccccc1", "c1ccc(C(=O)O)cc1", "Benzoic acid"),
            ("Oc1ccccc1C(=O)O", "O=C(O)c1ccccc1O", "Salicylic acid"),
            ("ClC(Cl)Cl", "C(Cl)(Cl)Cl", "Chloroform"),
            ("CN(C)C=O", "O=CN(C)C", "DMF")
        ];
        foreach (var (a, b, label) in permPairs)
        {
            Check(Equals(Functions.SmilesInchi(a), Functions.SmilesInchi(b)), $"InChI permutation invariance: {label}");
            Check(Equals(Functions.SmilesInchiKey(a), Functions.SmilesInchiKey(b)), $"InChIKey permutation invariance: {label}");
            cases++;
        }

        // 3. IUPAC InChIKey Stereoisomer Block Laws: Block 1 (connectivity, 14 chars) MUST match, Block 2 (stereo, 10 chars) MUST differ (10 cases)
        (string A, string B, string Label)[] stereoPairs =
        [
            ("CC(C)Cc1ccc([C@@H](C)C(=O)O)cc1", "CC(C)Cc1ccc([C@H](C)C(=O)O)cc1", "(S)/(R)-Ibuprofen"),
            ("C[C@H](O)C(=O)O", "C[C@@H](O)C(=O)O", "(S)/(R)-Lactic acid"),
            ("C[C@H](N)C(=O)O", "C[C@@H](N)C(=O)O", "L/D-Alanine"),
            ("N[C@@H](CO)C(=O)O", "N[C@H](CO)C(=O)O", "L/D-Serine"),
            ("COc1ccc2cc([C@H](C)C(=O)O)ccc2c1", "COc1ccc2cc([C@@H](C)C(=O)O)ccc2c1", "(S)/(R)-Naproxen"),
            (@"O=C(O)\C=C/C(=O)O", @"O=C(O)/C=C/C(=O)O", "Maleic (Z) vs Fumaric (E)"),
            (@"C\C=C/C", @"C/C=C/C", "(Z)- vs (E)-2-Butene"),
            (@"Cl\C=C/Cl", @"Cl/C=C/Cl", "(Z)- vs (E)-1,2-Dichloroethene"),
            ("O=C(O)[C@H](O)[C@@H](O)C(=O)O", "O=C(O)[C@H](O)[C@H](O)C(=O)O", "meso- vs L-Tartaric acid"),
            ("C[C@H](Cl)Br", "C[C@@H](Cl)Br", "(R)/(S)-1-Bromo-1-chloroethane")
        ];
        foreach (var (a, b, label) in stereoPairs)
        {
            var kA = (string)Functions.SmilesInchiKey(a);
            var kB = (string)Functions.SmilesInchiKey(b);
            var bA = kA.Split('-');
            var bB = kB.Split('-');
            Check(bA[0] == bB[0], $"Stereoisomer Block-1 connectivity MUST match for {label}: {kA} vs {kB}");
            Check(bA[1] != bB[1], $"Stereoisomer Block-2 stereochemistry MUST differ for {label}: {kA} vs {kB}");
            cases++;
        }

        // 4. 3-Way Round-Trip Invariance: SMILES -> InChI -> SMILES -> InChIKey, SMILES -> KET -> SMILES, and SMILES -> CDXML -> SMILES (30 * 3 = 90 cases)
        foreach (var c in CuratedCompounds.Where(x => x.CheckInchiParity).Take(30))
        {
            var expectedKey = (string)Functions.SmilesInchiKey(c.Smiles);
            var inchi = (string)Functions.SmilesInchi(c.Smiles);
            var ket = MoleculeRenderer.TryConvertToKet(c.Smiles)!;
            var cdxml = MoleculeRenderer.TryConvertToCdxml(c.Smiles)!;

            var backFromInchi = Functions.InchiSmiles(inchi) as string;
            Check(!string.IsNullOrWhiteSpace(backFromInchi), $"INCHI2SMILES:{c.Name}");
            Check(Equals(Functions.SmilesInchiKey(backFromInchi!), expectedKey), $"Round-trip SMILES->InChI->SMILES->InChIKey:{c.Name}");
            Check(Equals(Functions.InchiKey(inchi), expectedKey), $"INCHI2INCHIKEY == SMILES2INCHIKEY:{c.Name}");
            cases++;

            var backFromKet = MoleculeRenderer.TryConvertToSmiles(ket);
            Check(!string.IsNullOrWhiteSpace(backFromKet), $"Core KET->SMILES:{c.Name}");
            Check(Equals(Functions.SmilesInchiKey(backFromKet!), expectedKey), $"Round-trip SMILES->KET->SMILES->InChIKey:{c.Name}");
            Check(Equals(MoleculeRenderer.TryConvertToInchi(ket), inchi), $"Core KET->InChI == SMILES2INCHI:{c.Name}");
            Check(Equals(MoleculeRenderer.TryConvertToInchiKey(ket), expectedKey), $"Core KET->InChIKey == SMILES2INCHIKEY:{c.Name}");
            cases++;

            var backFromCdxml = MoleculeRenderer.TryConvertToSmiles(cdxml);
            Check(!string.IsNullOrWhiteSpace(backFromCdxml), $"Core CDXML->SMILES:{c.Name}");
            Check(Equals(Functions.SmilesInchiKey(backFromCdxml!), expectedKey), $"Round-trip SMILES->CDXML->SMILES->InChIKey:{c.Name}");
            cases++;
        }

        // 5. Exhaustive verification of ALL built-in offline catalog entries (104+ BuiltInNameOrCasKeys + all BuiltInSmilesKeys)
        var builtInKeys = PubChemResolver.BuiltInNameOrCasKeys.ToList();
        Check(builtInKeys.Count >= 100, $"Expected >= 100 built-in offline catalog entries, got {builtInKeys.Count}");
        foreach (var entryKey in builtInKeys)
        {
            var resolved = PubChemResolver.ResolveNameToSmilesOffline(entryKey);
            Check(!string.IsNullOrWhiteSpace(resolved), $"Offline catalog '{entryKey}' resolved to SMILES");
            // Verify case-insensitive & padded lookup
            Check(PubChemResolver.ResolveNameToSmilesOffline("  " + entryKey.ToUpperInvariant() + "  ") == resolved,
                $"Offline catalog case/trim invariance for '{entryKey}'");
            // Verify the resolved SMILES is chemically valid in Indigo
            var info = MoleculeRenderer.TryGetMoleculeInfo(resolved!);
            Check(info != null && info.MolecularWeight > 0 && !string.IsNullOrEmpty(info.Formula),
                $"Offline catalog '{entryKey}' -> '{resolved}' parses to valid molecule");
            cases++;
        }

        foreach (var smKey in PubChemResolver.BuiltInSmilesKeys)
        {
            var info = MoleculeRenderer.TryGetMoleculeInfo(smKey);
            Check(info != null && info.MolecularWeight > 0, $"BuiltInSmilesKey '{smKey}' is chemically valid");
            var (cname, iupac) = PubChemResolver.ResolveCompound(smKey, timeoutMs: 1);
            Check(!string.IsNullOrWhiteSpace(cname) && !string.IsNullOrWhiteSpace(iupac),
                $"BuiltInSmilesKey '{smKey}' resolves offline name '{cname}' / '{iupac}'");
            var resolvedCas = PubChemResolver.ResolveSmilesToCasOffline(smKey);
            Check(!string.IsNullOrWhiteSpace(resolvedCas) && PubChemResolver.IsValidCasNumber(resolvedCas),
                $"BuiltInSmilesKey '{smKey}' resolves valid offline CAS '{resolvedCas}'");
            cases++;
        }

        // 5b. Full offline bidirectional CAS catalog verification (CAS2SMILES, CAS2NAME, NAME2CAS, SMILES2CAS)
        foreach (var casKey in PubChemResolver.BuiltInCasKeys)
        {
            Check(PubChemResolver.IsValidCasNumber(casKey), $"BuiltInCasKey '{casKey}' passes check digit");
            var smRes = Functions.CasSmiles(casKey);
            var nmRes = Functions.CasName(casKey);
            Check(smRes is string smStr && !string.IsNullOrWhiteSpace(smStr), $"CAS2SMILES('{casKey}') resolves offline");
            Check(nmRes is string nmStr && !string.IsNullOrWhiteSpace(nmStr), $"CAS2NAME('{casKey}') resolves offline");
            Check(Functions.NameCas((string)nmRes!) is string backCas && PubChemResolver.IsValidCasNumber(backCas),
                $"NAME2CAS('{nmRes}') resolves valid CAS offline");
            cases++;
        }

        // 6. ACS / CAS Registry Number Mathematical Checksum Matrix (100+ cases)
        var validCasNumbers = CuratedCompounds
            .Where(c => !string.IsNullOrWhiteSpace(c.CasNumber))
            .Select(c => (c.Name, Cas: c.CasNumber!))
            .ToList();

        foreach (var (name, cas) in validCasNumbers)
        {
            Check(PubChemResolver.IsValidCasNumber(cas), $"Real CAS '{cas}' ({name}) MUST pass mathematical check-digit test");
            cases++;
        }

        // Single-digit corruption attack on 25 real CAS numbers (corrupting check digit & body digit MUST always fail!)
        foreach (var (name, cas) in validCasNumbers.Take(25))
        {
            // Corrupt last (check) digit by +1 mod 10
            int lastDigit = cas[cas.Length - 1] - '0';
            string badCheck = cas.Substring(0, cas.Length - 1) + ((lastDigit + 1) % 10);
            Check(!PubChemResolver.IsValidCasNumber(badCheck), $"Corrupted check-digit CAS '{badCheck}' ({name}) MUST fail");
            Check(PubChemResolver.ResolveNameToSmilesOffline(badCheck) == null, $"Corrupted CAS '{badCheck}' offline returns null");
            Check(Equals(Functions.NameSmiles(badCheck), ExcelError.ExcelErrorNA), $"NAME2SMILES('{badCheck}') rejects locally as #N/A");
            Check(Equals(Functions.CasSmiles(badCheck), ExcelError.ExcelErrorValue), $"CAS2SMILES('{badCheck}') rejects invalid check digit as #VALUE!");
            Check(Equals(Functions.CasName(badCheck), ExcelError.ExcelErrorValue), $"CAS2NAME('{badCheck}') rejects invalid check digit as #VALUE!");
            Check(Equals(Functions.NameCas(badCheck), ExcelError.ExcelErrorNA), $"NAME2CAS('{badCheck}') rejects invalid check digit locally as #N/A");
            cases++;

            // Corrupt first body digit by +1 mod 10 (avoiding leading zero change to invalid length)
            int firstDigit = cas[0] - '0';
            int altFirst = firstDigit == 9 ? 1 : firstDigit + 1;
            string badBody = altFirst + cas.Substring(1);
            Check(!PubChemResolver.IsValidCasNumber(badBody), $"Corrupted body-digit CAS '{badBody}' ({name}) MUST fail");
            cases++;
        }

        // Malformed CAS format rejections
        string[] malformedCas =
        [
            "", "   ", "5-78-2", "12345678-12-3", "50-7-2", "50-789-2", "50-78-22",
            "00-78-2", "050-78-2", "50-78-X", "AA-BB-C", "50782", "50-78", "-50-78-2", "50-78-2-"
        ];
        foreach (var bad in malformedCas)
        {
            Check(!PubChemResolver.IsValidCasNumber(bad), $"Malformed CAS '{bad}' MUST be rejected");
            cases++;
        }

        // 7. Strict format & query/reaction error guardrails on conversion UDFs (incl. CAS2* / SMILES2CAS / synonym parser)
        foreach (var bad in new[] { "CCO", "Aspirin", "" })
        {
            Check(Equals(Functions.InchiSmiles(bad), ExcelError.ExcelErrorValue), $"INCHI2SMILES('{bad}') -> #VALUE!");
            Check(Equals(Functions.InchiKey(bad), ExcelError.ExcelErrorValue), $"INCHI2INCHIKEY('{bad}') -> #VALUE!");
            Check(Equals(Functions.CasSmiles(bad), ExcelError.ExcelErrorValue), $"CAS2SMILES('{bad}') -> #VALUE!");
            Check(Equals(Functions.CasName(bad), ExcelError.ExcelErrorValue), $"CAS2NAME('{bad}') -> #VALUE!");
            cases += 4;
        }
        Check(Equals(Functions.NameCas(""), ExcelError.ExcelErrorValue), "NAME2CAS('') -> #VALUE!");
        Check(Equals(Functions.NameCas("50-78-2"), "50-78-2"), "NAME2CAS passes through valid CAS cleanly");
        cases += 2;
        foreach (var nonSmiles in new[] { MoleculeRenderer.TryConvertToInchi("CCO")!, MoleculeRenderer.TryConvertToKet("CCO")!, MoleculeRenderer.TryConvertToCdxml("CCO")! })
        {
            Check(Equals(Functions.SmilesInchi(nonSmiles), ExcelError.ExcelErrorValue), "SMILES2INCHI rejects non-SMILES -> #VALUE!");
            Check(Equals(Functions.SmilesInchiKey(nonSmiles), ExcelError.ExcelErrorValue), "SMILES2INCHIKEY rejects non-SMILES -> #VALUE!");
            Check(Equals(Functions.SmilesCas(nonSmiles), ExcelError.ExcelErrorValue), "SMILES2CAS rejects non-SMILES -> #VALUE!");
            cases += 3;
        }
        foreach (var rxnOrQuery in new[] { "*c1ccccc1", "CC(=O)O.OCC>>CC(=O)OCC.O" })
        {
            Check(Equals(Functions.SmilesInchi(rxnOrQuery), ExcelError.ExcelErrorNA), $"SMILES2INCHI('{rxnOrQuery}') -> #N/A");
            Check(Equals(Functions.SmilesInchiKey(rxnOrQuery), ExcelError.ExcelErrorNA), $"SMILES2INCHIKEY('{rxnOrQuery}') -> #N/A");
            Check(Equals(Functions.SmilesCas(rxnOrQuery), ExcelError.ExcelErrorNA), $"SMILES2CAS('{rxnOrQuery}') -> #N/A");
            cases += 3;
        }

        // PubChem /synonyms/JSON CAS extraction parser checks (skip bad checksums, prefer bare CAS, fallback CAS-prefix)
        Check(PubChemResolver.ExtractFirstValidCasFromSynonymsJson(
            "{\"InformationList\":{\"Information\":[{\"CID\":2244,\"Synonym\":[\"aspirin\",\"50-78-3\",\"50-78-2\",\"CAS-58-08-2\"]}]}}") == "50-78-2",
            "Synonym parser skips invalid checksum 50-78-3 and picks bare 50-78-2");
        Check(PubChemResolver.ExtractFirstValidCasFromSynonymsJson(
            "{\"InformationList\":{\"Information\":[{\"CID\":2244,\"Synonym\":[\"aspirin\",\"CAS-50-78-2\"]}]}}") == "50-78-2",
            "Synonym parser falls back to CAS-prefixed token when no bare CAS exists");
        Check(PubChemResolver.ExtractFirstValidCasFromSynonymsJson(
            "{\"InformationList\":{\"Information\":[{\"CID\":2244,\"Synonym\":[\"aspirin\",\"50-78-3\",\"not-a-cas\"]}]}}") == null,
            "Synonym parser returns null when no valid CAS synonym exists");
        cases += 3;

        PassStrictUnitSuite("Strict Unit 5: Identifiers, Standard InChI/InChIKey, Offline Catalog & CAS Checksum", cases, 300);
    }
}
