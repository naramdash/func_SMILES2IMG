using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;

namespace Smiles2Img.Tests.Unit.Strict;

/// <summary>
/// Independent authoritative chemical reference constants and curated compound benchmarks.
/// Sources:
/// - Standard Atomic Weights: IUPAC CIAAW 2021 (Pure Appl. Chem. 2022, 94, 573-600)
/// - Monoisotopic Nuclide Masses: AME 2020 (Chinese Physics C 2021, 45, 030003)
/// - TPSA Fragment Increments: Ertl, Rohde &amp; Selzer (2000, J. Med. Chem. 43, 3714-3717, Table 1)
/// - Compound Structures, CAS Numbers &amp; InChIKeys: PubChem / IUPAC / WHO INN
/// </summary>
internal static class AuthoritativeChemistryData
{
    // IUPAC 2021 conventional standard atomic weights (g/mol)
    internal static readonly Dictionary<string, double> IupacAtomicWeights = new(StringComparer.Ordinal)
    {
        ["H"]  = 1.0080,
        ["B"]  = 10.81,
        ["C"]  = 12.011,
        ["N"]  = 14.007,
        ["O"]  = 15.999,
        ["F"]  = 18.998403162,
        ["Na"] = 22.98976928,
        ["Mg"] = 24.305,
        ["Si"] = 28.085,
        ["P"]  = 30.973761998,
        ["S"]  = 32.06,
        ["Cl"] = 35.45,
        ["K"]  = 39.0983,
        ["Ca"] = 40.078,
        ["Fe"] = 55.845,
        ["Br"] = 79.904,
        ["Se"] = 78.971,
        ["I"]  = 126.90447,
        ["Pt"] = 195.084,
        ["Li"] = 6.94
    };

    // AME 2020 exact masses of the most abundant natural isotope (Da)
    internal static readonly Dictionary<string, double> AmeMonoisotopicMasses = new(StringComparer.Ordinal)
    {
        ["H"]  = 1.00782503223,
        ["B"]  = 11.00930536,     // 11B (80.1%)
        ["C"]  = 12.00000000000,  // 12C (98.93%)
        ["N"]  = 14.00307400443,  // 14N (99.63%)
        ["O"]  = 15.99491461957,  // 16O (99.76%)
        ["F"]  = 18.99840316273,  // 19F (100%)
        ["Na"] = 22.9897692820,   // 23Na (100%)
        ["Mg"] = 23.985041697,    // 24Mg (78.99%)
        ["Si"] = 27.97692653465,  // 28Si (92.22%)
        ["P"]  = 30.97376199842,  // 31P (100%)
        ["S"]  = 31.9720711744,   // 32S (94.99%)
        ["Cl"] = 34.968852682,    // 35Cl (75.76%)
        ["K"]  = 38.9637064864,   // 39K (93.26%)
        ["Ca"] = 39.962590863,    // 40Ca (96.94%)
        ["Fe"] = 55.93493633,     // 56Fe (91.75%)
        ["Se"] = 79.9165218,      // 80Se (49.61%)
        ["Br"] = 78.9183376,      // 79Br (50.69%)
        ["I"]  = 126.9044719,     // 127I (100%)
        ["Pt"] = 194.9647917,     // 195Pt (33.83%)
        ["Li"] = 7.0160034366     // 7Li (92.41%)
    };

    // AME 2020 exact nuclide masses for isotope-labeled probes
    internal const double Mass2H  = 2.01410177811;
    internal const double Mass13C = 13.00335483507;
    internal const double Mass15N = 15.00010889888;
    internal const double Mass18O = 17.99915961286;
    internal const double Mass18F = 18.000937326;
    internal const double Mass37Cl = 36.965902602;
    internal const double Mass81Br = 80.9162897;

    private static readonly Regex FormulaTokenRegex = new(@"([A-Z][a-z]?)(\d*)", RegexOptions.Compiled);
    private static readonly Regex ChargeSuffixRegex = new(@"([+-])(\d*)$", RegexOptions.Compiled);
    private const double ElectronMassDa = 0.000548579909;

    /// <summary>
    /// Computes independent first-principles average MW (IUPAC 2021) and monoisotopic exact mass (AME 2020,
    /// including electron-mass correction on charged ions) directly from a Hill chemical formula string.
    /// </summary>
    internal static (double AverageMw, double MonoisotopicMass) ComputeTheoreticalMassFromFormula(string hillFormula)
    {
        int netCharge = 0;
        string body = hillFormula;
        var cm = ChargeSuffixRegex.Match(hillFormula);
        if (cm.Success)
        {
            int sign = cm.Groups[1].Value == "+" ? 1 : -1;
            int mag = string.IsNullOrEmpty(cm.Groups[2].Value) ? 1 : int.Parse(cm.Groups[2].Value, CultureInfo.InvariantCulture);
            netCharge = sign * mag;
            body = hillFormula.Substring(0, cm.Index);
        }

        double avg = 0.0;
        double mono = 0.0;
        int parsedLength = 0;
        foreach (Match m in FormulaTokenRegex.Matches(body))
        {
            string elem = m.Groups[1].Value;
            int count = string.IsNullOrEmpty(m.Groups[2].Value) ? 1 : int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture);
            parsedLength += m.Length;
            if (!IupacAtomicWeights.TryGetValue(elem, out var aw) || !AmeMonoisotopicMasses.TryGetValue(elem, out var mm))
                throw new InvalidOperationException($"Missing authoritative atomic constant for element '{elem}' in '{hillFormula}'");
            avg += aw * count;
            mono += mm * count;
        }
        if (parsedLength != body.Length)
            throw new InvalidOperationException($"Formula '{hillFormula}' could not be completely tokenized.");
        mono -= netCharge * ElectronMassDa;
        return (avg, mono);
    }

    internal sealed class ReferenceCompound
    {
        public string Name { get; }
        public string Category { get; }
        public string Smiles { get; }
        public string HillFormula { get; }
        public int HeavyAtoms { get; }
        public int Rings { get; }
        public int AromaticRings { get; }
        public int Sp3Carbons { get; }
        public int TotalCarbons { get; }
        public double TpsaNoSp { get; }
        public double TpsaWithSp { get; }
        public string? InchiKey { get; }
        public string? CasNumber { get; }
        public bool CheckInchiParity { get; }

        public ReferenceCompound(
            string name,
            string category,
            string smiles,
            string hillFormula,
            int heavyAtoms,
            int rings,
            int aromaticRings,
            int sp3Carbons,
            int totalCarbons,
            double tpsaNoSp,
            double tpsaWithSp,
            string? inchiKey = null,
            string? casNumber = null,
            bool checkInchiParity = true)
        {
            Name = name;
            Category = category;
            Smiles = smiles;
            HillFormula = hillFormula;
            HeavyAtoms = heavyAtoms;
            Rings = rings;
            AromaticRings = aromaticRings;
            Sp3Carbons = sp3Carbons;
            TotalCarbons = totalCarbons;
            TpsaNoSp = tpsaNoSp;
            TpsaWithSp = tpsaWithSp;
            InchiKey = inchiKey;
            CasNumber = casNumber;
            CheckInchiParity = checkInchiParity;
        }

        public double ExpectedFsp3 => TotalCarbons == 0 ? 0.0 : Math.Round((double)Sp3Carbons / TotalCarbons, 2, MidpointRounding.AwayFromZero);
    }

    internal static readonly ReferenceCompound[] CuratedCompounds =
    [
        // ================= 20 Proteinogenic L-Amino Acids =================
        new("Glycine",           "AminoAcid", "NCC(=O)O",                           "C2H5NO2",     5,  0, 0, 1, 2,  63.32,  63.32, "DHMQDGOQFOQNFH-UHFFFAOYSA-N", "56-40-6"),
        new("L-Alanine",         "AminoAcid", "C[C@H](N)C(=O)O",                    "C3H7NO2",     6,  0, 0, 2, 3,  63.32,  63.32, "QNAYBMKLOCPYGJ-REOHCLBHSA-N", "56-41-7"),
        new("L-Valine",          "AminoAcid", "CC(C)[C@H](N)C(=O)O",                "C5H11NO2",    8,  0, 0, 4, 5,  63.32,  63.32, "KZSNJWFQEVHDMF-BYPYZUCNSA-N", "72-18-4"),
        new("L-Leucine",         "AminoAcid", "CC(C)C[C@H](N)C(=O)O",               "C6H13NO2",    9,  0, 0, 5, 6,  63.32,  63.32, "ROHFNLRQFUQHCH-YFKPBYRVSA-N", "61-90-5"),
        new("L-Isoleucine",      "AminoAcid", "CC[C@H](C)[C@H](N)C(=O)O",           "C6H13NO2",    9,  0, 0, 5, 6,  63.32,  63.32, "AGPKZVBTJJNPAG-WHFBIAKZSA-N", "73-32-5"),
        new("L-Proline",         "AminoAcid", "O=C(O)[C@@H]1CCCN1",                 "C5H9NO2",     8,  1, 0, 4, 5,  49.33,  49.33, "ONIBWKKTOPOVIA-BYPYZUCNSA-N", "147-85-3"),
        new("L-Phenylalanine",   "AminoAcid", "N[C@@H](Cc1ccccc1)C(=O)O",           "C9H11NO2",   12,  1, 1, 2, 9,  63.32,  63.32, "COLNVLDHVKWLRT-QMMMGPOBSA-N", "63-91-2"),
        new("L-Tyrosine",        "AminoAcid", "N[C@@H](Cc1ccc(O)cc1)C(=O)O",        "C9H11NO3",   13,  1, 1, 2, 9,  83.55,  83.55, "OUYCCCASQSFEME-QMMMGPOBSA-N", "60-18-4"),
        new("L-Tryptophan",      "AminoAcid", "N[C@@H](Cc1c[nH]c2ccccc12)C(=O)O",   "C11H12N2O2", 15,  2, 2, 2, 11, 79.11,  79.11, "QIVBCDIJIAJPQS-VIFPVBQESA-N", "73-22-3"),
        new("L-Serine",          "AminoAcid", "N[C@@H](CO)C(=O)O",                  "C3H7NO3",     7,  0, 0, 2, 3,  83.55,  83.55, "MTCFGRXMJLQNBG-REOHCLBHSA-N", "56-45-1"),
        new("L-Threonine",       "AminoAcid", "C[C@@H](O)[C@H](N)C(=O)O",           "C4H9NO3",     8,  0, 0, 3, 4,  83.55,  83.55, "AYFVYJQAPQTCCC-GBXIJSLDSA-N", "72-19-5"),
        new("L-Cysteine",        "AminoAcid", "N[C@@H](CS)C(=O)O",                  "C3H7NO2S",    7,  0, 0, 2, 3,  63.32, 102.12, "XUJNEKJLAYXESH-REOHCLBHSA-N", "52-90-4"),
        new("L-Methionine",      "AminoAcid", "CSCC[C@H](N)C(=O)O",                 "C5H11NO2S",   9,  0, 0, 4, 5,  63.32,  88.62, "FFEARJCKVFRZRR-BYPYZUCNSA-N", "63-68-3"),
        new("L-Asparagine",      "AminoAcid", "NC(=O)C[C@H](N)C(=O)O",              "C4H8N2O3",    9,  0, 0, 2, 4, 106.41, 106.41, "DCXYFEDJOCDNAF-REOHCLBHSA-N", "70-47-3"),
        new("L-Glutamine",       "AminoAcid", "NC(=O)CC[C@H](N)C(=O)O",             "C5H10N2O3",  10,  0, 0, 3, 5, 106.41, 106.41, "ZDXPYRJPNDTMRX-VKHMYHEASA-N", "56-85-9"),
        new("L-Aspartic Acid",   "AminoAcid", "N[C@@H](CC(=O)O)C(=O)O",             "C4H7NO4",     9,  0, 0, 2, 4, 100.62, 100.62, "CKLJMWTZIZZHCS-REOHCLBHSA-N", "56-84-8"),
        new("L-Glutamic Acid",   "AminoAcid", "N[C@@H](CCC(=O)O)C(=O)O",            "C5H9NO4",    10,  0, 0, 3, 5, 100.62, 100.62, "WHUUTDBJXJRKMK-VKHMYHEASA-N", "56-86-0"),
        new("L-Lysine",          "AminoAcid", "NCCCC[C@H](N)C(=O)O",                "C6H14N2O2",  10,  0, 0, 5, 6,  89.34,  89.34, "KDXKERNSBIXSRK-YFKPBYRVSA-N", "56-87-1"),
        new("L-Arginine",        "AminoAcid", "NC(=N)NCCC[C@H](N)C(=O)O",           "C6H14N4O2",  12,  0, 0, 4, 6, 125.22, 125.22, "ODKSFYDXXFIFQN-BYPYZUCNSA-N", "74-79-3"),
        new("L-Histidine",       "AminoAcid", "N[C@@H](Cc1c[nH]cn1)C(=O)O",         "C6H9N3O2",   11,  1, 1, 2, 6,  92.00,  92.00, "HNDVDQJCIGZPNO-YFKPBYRVSA-N", "71-00-1"),

        // ================= Nucleobases & Nucleotides =================
        new("Adenine",           "Nucleobase", "Nc1ncnc2[nH]cnc12",                 "C5H5N5",     10,  2, 2, 0, 5,  80.48,  80.48, "GFFGJBXGBJISGV-UHFFFAOYSA-N", "73-24-5"),
        new("Guanine",           "Nucleobase", "Nc1nc2[nH]cnc2c(=O)[nH]1",          "C5H5N5O",    11,  2, 2, 0, 5, 100.45, 100.45, "UYTPUPDQBNUYGX-UHFFFAOYSA-N", "73-40-5"),
        new("Cytosine",          "Nucleobase", "Nc1cc[nH]c(=O)n1",                  "C4H5N3O",     8,  1, 1, 0, 4,  71.77,  71.77, "OPTASPLRGRRNAP-UHFFFAOYSA-N", "71-30-7"),
        new("Thymine",           "Nucleobase", "Cc1c[nH]c(=O)[nH]c1=O",             "C5H6N2O2",    9,  1, 1, 1, 5,  65.72,  65.72, "RWQNBRDOKXIBIV-UHFFFAOYSA-N", "65-71-4"),
        new("Uracil",            "Nucleobase", "O=c1cc[nH]c(=O)[nH]1",              "C4H4N2O2",    8,  1, 1, 0, 4,  65.72,  65.72, "ISAKRJDGNUQOIC-UHFFFAOYSA-N", "66-22-8"),
        new("Adenosine",         "Nucleoside", "Nc1ncnc2c1ncn2[C@@H]1O[C@H](CO)[C@@H](O)[C@H]1O", "C10H13N5O4", 19, 3, 2, 5, 10, 139.54, 139.54, "OIRDTQYFTABQOQ-KQYNXXCUSA-N", "58-61-7"),
        new("ATP",               "Nucleotide", "Nc1ncnc2c1ncn2[C@@H]1O[C@H](COP(=O)(O)OP(=O)(O)OP(=O)(O)O)[C@@H](O)[C@H]1O", "C10H16N5O13P3", 31, 3, 2, 5, 10, 279.05, 308.50, "ZKHQWZAMYRWXGA-KQYNXXCUSA-N", "56-65-5"),

        // ================= FDA Drugs & Bioactives =================
        new("Aspirin",           "Drug", "CC(=O)Oc1ccccc1C(=O)O",                   "C9H8O4",     13,  1, 1, 1, 9,  63.60,  63.60, "BSYNRYMUTXBXSQ-UHFFFAOYSA-N", "50-78-2"),
        new("Paracetamol",       "Drug", "CC(=O)Nc1ccc(O)cc1",                      "C8H9NO2",    11,  1, 1, 1, 8,  49.33,  49.33, "RZVAJINKPMORJF-UHFFFAOYSA-N", "103-90-2"),
        new("(S)-Ibuprofen",     "Drug", "CC(C)Cc1ccc([C@@H](C)C(=O)O)cc1",         "C13H18O2",   15,  1, 1, 6, 13, 37.30,  37.30, "HEFNNWSXXWATRW-SNVBAGLBSA-N", "51146-56-6"),
        new("(R)-Ibuprofen",     "Drug", "CC(C)Cc1ccc([C@H](C)C(=O)O)cc1",          "C13H18O2",   15,  1, 1, 6, 13, 37.30,  37.30, "HEFNNWSXXWATRW-JTQLQIEISA-N", "51146-57-7"),
        new("(S)-Naproxen",      "Drug", "COc1ccc2cc([C@H](C)C(=O)O)ccc2c1",        "C14H14O3",   17,  2, 2, 3, 14, 46.53,  46.53, "CMWTZPSULFXXJA-VIFPVBQESA-N", "22204-53-1"),
        new("Diclofenac",        "Drug", "O=C(O)Cc1ccccc1Nc1c(Cl)cccc1Cl",          "C14H11Cl2NO2", 19, 2, 2, 1, 14, 49.33, 49.33, "DCOPUUMXTXDBNB-UHFFFAOYSA-N", "15307-86-5"),
        new("Indomethacin",      "Drug", "COc1ccc2c(c1)c(CC(=O)O)c(C)n2C(=O)c1ccc(Cl)cc1", "C19H16ClNO4", 25, 3, 3, 3, 19, 68.53, 68.53, "CGIGDMFJXJATDK-UHFFFAOYSA-N", "53-86-1"),
        new("Celecoxib",         "Drug", "Cc1ccc(-c2cc(C(F)(F)F)nn2-c2ccc(S(N)(=O)=O)cc2)cc1", "C17H14F3N3O2S", 26, 3, 3, 2, 17, 77.98, 86.36, "RZEKVGVHFLEQIL-UHFFFAOYSA-N", "169590-42-5"),
        new("Caffeine",          "Drug", "Cn1cnc2c1c(=O)n(C)c(=O)n2C",              "C8H10N4O2",  14,  2, 2, 3, 8,  61.82,  61.82, "RYYVLZVUVIJVGH-UHFFFAOYSA-N", "58-08-2"),
        new("Theophylline",      "Drug", "Cn1c2[nH]cnc2c(=O)n(C)c1=O",              "C7H8N4O2",   13,  2, 2, 2, 7,  72.68,  72.68, "ZFXYFBGIUFBOJW-UHFFFAOYSA-N", "58-55-9"),
        new("Theobromine",       "Drug", "Cn1cnc2c1c(=O)[nH]c(=O)n2C",              "C7H8N4O2",   13,  2, 2, 2, 7,  72.68,  72.68, "YAPQBXQYLJRXSA-UHFFFAOYSA-N", "83-67-0"),
        new("Nicotine",          "Drug", "CN1CCC[C@H]1c2cccnc2",                    "C10H14N2",   12,  2, 1, 5, 10, 16.13,  16.13, "SNICXCGAKADSCV-JTQLQIEISA-N", "54-11-5"),
        new("Dopamine",          "Drug", "NCCc1ccc(O)c(O)c1",                       "C8H11NO2",   11,  1, 1, 2, 8,  66.48,  66.48, "VYFYYTLLBUKUHU-UHFFFAOYSA-N", "51-61-6"),
        new("Serotonin",         "Drug", "NCCc1c[nH]c2ccc(O)cc12",                  "C10H12N2O",  13,  2, 2, 2, 10, 62.04,  62.04, "QZAYGJVTTNCVMB-UHFFFAOYSA-N", "50-67-9"),
        new("Epinephrine",       "Drug", "CNC[C@H](O)c1ccc(O)c(O)c1",               "C9H13NO3",   13,  1, 1, 3, 9,  72.72,  72.72, "UCTWMZQNUQWSLP-VIFPVBQESA-N", "51-43-4"),
        new("Norepinephrine",    "Drug", "NC[C@H](O)c1ccc(O)c(O)c1",                "C8H11NO3",   12,  1, 1, 2, 8,  86.71,  86.71, "SFLSHLFXELFNJZ-QMMMGPOBSA-N", "51-41-2"),
        new("GABA",              "Drug", "NCCCC(=O)O",                              "C4H9NO2",     7,  0, 0, 3, 4,  63.32,  63.32, "BTCSSZJGUNDROE-UHFFFAOYSA-N", "56-12-2"),
        new("Histamine",         "Drug", "NCCc1c[nH]cn1",                           "C5H9N3",      8,  1, 1, 2, 5,  54.70,  54.70, "NTYJJOPFIAHURM-UHFFFAOYSA-N", "51-45-6"),
        new("Acetylcholine",     "Drug", "CC(=O)OCC[N+](C)(C)C",                    "C7H16NO2+",  10,  0, 0, 6, 7,  26.30,  26.30, "OIPILFWXSMYKGL-UHFFFAOYSA-N", null, false),
        new("Metformin",         "Drug", "CN(C)C(=N)NC(=N)N",                       "C4H11N5",     9,  0, 0, 2, 4,  88.99,  88.99, "XZWYZXLIPXDOLR-UHFFFAOYSA-N", "657-24-9"),
        new("Atorvastatin",      "Drug", "CC(C)c1c(C(=O)Nc2ccccc2)c(c(n1CC[C@@H](C[C@@H](CC(=O)O)O)O)c3ccc(F)cc3)c4ccccc4", "C33H35FN2O5", 41, 4, 4, 9, 33, 111.79, 111.79, "XUKUURHRXDUEBC-SVBPBHIXSA-N", "134523-00-5"),
        new("Warfarin",          "Drug", "CC(=O)CC(c1ccccc1)c1c(O)c2ccccc2oc1=O",   "C19H16O4",   23,  3, 3, 3, 19, 67.51,  67.51, "PJVWKTKQMONHTI-UHFFFAOYSA-N", "81-81-2"),
        new("Fluoxetine",        "Drug", "CNCCC(Oc1ccc(C(F)(F)F)cc1)c1ccccc1",      "C17H18F3NO", 22,  2, 2, 5, 17, 21.26,  21.26, "RTHCYVBBDHJXIQ-UHFFFAOYSA-N", "54910-89-3"),
        new("Diazepam",          "Drug", "CN1C(=O)CN=C(c2ccccc2)c2cc(Cl)ccc21",     "C16H13ClN2O", 20, 3, 2, 2, 16, 32.67,  32.67, "AAOVKJBEBIDNHE-UHFFFAOYSA-N", "439-14-5"),
        new("Lidocaine",         "Drug", "CCN(CC)CC(=O)Nc1c(C)cccc1C",              "C14H22N2O",  17,  1, 1, 7, 14, 32.34,  32.34, "NNJVILVZKWQKPM-UHFFFAOYSA-N", "137-58-6"),
        new("Penicillin G",      "Drug", "CC1([C@@H](N2[C@H](S1)[C@@H](C2=O)NC(=O)Cc3ccccc3)C(=O)O)C", "C16H18N2O4S", 23, 3, 1, 7, 16, 86.71, 112.01, "JGSARLDLIJGVTE-MBNYWOFBSA-N", "61-33-6"),
        new("Amoxicillin",       "Drug", "CC1([C@@H](N2[C@H](S1)[C@@H](C2=O)NC(=O)[C@@H](c3ccc(O)cc3)N)C(=O)O)C", "C16H19N3O5S", 25, 3, 1, 7, 16, 132.96, 158.26, "LSQZJLSUYDQPKJ-NJBDSQKTSA-N", "26787-78-0"),
        new("Ciprofloxacin",     "Drug", "O=C(O)c1cn(C2CC2)c2cc(N3CCNCC3)c(F)cc2c1=O", "C17H18FN3O3", 24, 4, 2, 7, 17, 74.57, 74.57, "MYSWGUAQZAJSOK-UHFFFAOYSA-N", "85721-33-1"),
        new("Sulfamethoxazole",  "Drug", "Cc1cc(NS(=O)(=O)c2ccc(N)cc2)no1",         "C10H11N3O3S", 17, 2, 2, 1, 10, 98.20, 106.58, "JLKIGFTWXXRPMT-UHFFFAOYSA-N", "723-46-6"),
        new("Trimethoprim",      "Drug", "COc1cc(Cc2cnc(N)nc2N)cc(OC)c1OC",         "C14H18N4O3", 21,  2, 2, 4, 14, 105.51, 105.51, "IEDVJHCEMCRBQM-UHFFFAOYSA-N", "738-70-5"),
        new("Zidovudine",        "Drug", "Cc1cn([C@H]2C[C@H](N=[N+]=[N-])[C@@H](CO)O2)c(=O)[nH]c1=O", "C10H13N5O4", 19, 2, 1, 6, 10, 133.08, 133.08, null, "30516-87-1", false),
        new("Bortezomib",        "Drug", "CC(C)C[C@H](NC(=O)[C@H](Cc1ccccc1)NC(=O)c1cnccn1)B(O)O", "C19H25BN4O4", 28, 2, 2, 7, 19, 124.44, 124.44, "GXJABQQUPOEUTA-RDJZCZTQSA-N", "179324-69-7"),
        new("Morphine",          "Drug", "CN1CC[C@]23[C@@H]4Oc5c3c(C[C@@H]1[C@@H]2C=C[C@@H]4O)ccc5O", "C17H19NO3", 21, 5, 1, 9, 17, 52.93, 52.93, "BQJCRHHNABKAKU-ORWBNGGBSA-N", "57-27-2"),
        new("Codeine",           "Drug", "COc1ccc2c3c1O[C@H]1[C@@H](O)C=C[C@H]4[C@@H](C2)N(C)CC[C@]314", "C18H21NO3", 22, 5, 1, 10, 18, 41.93, 41.93, "OROGSEYTTFOCAN-DNJOTXNNSA-N", "76-57-3"),
        new("Artemisinin",       "Drug", "C[C@@H]1CC[C@H]2[C@@H](C)C(=O)O[C@@H]3O[C@@]4(C)CC[C@@H]1[C@]23OO4", "C15H22O5", 20, 5, 0, 14, 15, 53.99, 53.99, "BLUAFEHZUWYNDE-GZEPNZDPSA-N", "63968-64-9"),
        new("Cholesterol",       "Drug", "C[C@H](CCCC(C)C)[C@H]1CC[C@@H]2[C@@]1(CC[C@H]3[C@H]2CC=C4[C@@]3(CC[C@@H](C4)O)C)C", "C27H46O", 28, 4, 0, 25, 27, 20.23, 20.23, "HVYWMOMLDIMFJA-DPAQBDIFSA-N", "57-88-5"),
        new("Paclitaxel",        "Drug", "CC1=C2[C@@]([C@]([C@H]([C@@H]3[C@]4([C@H](OC4)C[C@@H]([C@]3(C(=O)[C@@H]2OC(=O)C)C)O)OC(=O)C)OC(=O)c5ccccc5)(C[C@@H]1OC(=O)[C@H](O)[C@@H](NC(=O)c6ccccc6)c7ccccc7)O)(C)C", "C47H51NO14", 62, 7, 3, 21, 47, 221.29, 221.29, "RCINICONZNJXQF-MZXODVADSA-N", "33069-62-4"),
        new("Cyclosporine A",    "Drug", @"CC[C@@H]1NC(=O)[C@H]([C@H](O)[C@H](C)C\C=C\C)N(C)C(=O)[C@H](C(C)C)N(C)C(=O)[C@H](CC(C)C)N(C)C(=O)[C@H](CC(C)C)N(C)C(=O)[C@H](C)NC(=O)[C@H](C)NC(=O)[C@H](CC(C)C)N(C)C(=O)[C@@H](NC(=O)[C@H](CC(C)C)N(C)C(=O)CN(C)C1=O)C(C)C", "C62H111N11O12", 85, 1, 0, 49, 62, 278.80, 278.80, "PMATZTZNYRCHOR-RCAXAPJVSA-N", "59865-13-3"),

        // ================= Solvents, Acids, Sugars & Lab Reagents =================
        new("Water",             "Solvent", "O",                                    "H2O",         1,  0, 0, 0, 0,  31.50,  31.50, "XLYOFNOQVPJJNP-UHFFFAOYSA-N", "7732-18-5"),
        new("Methanol",          "Solvent", "CO",                                   "CH4O",        2,  0, 0, 1, 1,  20.23,  20.23, "OKKJLVBELUTLKV-UHFFFAOYSA-N", "67-56-1"),
        new("Ethanol",           "Solvent", "CCO",                                  "C2H6O",       3,  0, 0, 2, 2,  20.23,  20.23, "LFQSCWFLJHTTHZ-UHFFFAOYSA-N", "64-17-5"),
        new("Isopropanol",       "Solvent", "CC(C)O",                               "C3H8O",       4,  0, 0, 3, 3,  20.23,  20.23, "KFZMGEQAYNKOFK-UHFFFAOYSA-N", "67-63-0"),
        new("Acetone",           "Solvent", "CC(=O)C",                              "C3H6O",       4,  0, 0, 2, 3,  17.07,  17.07, "CSCPPACGZOOCGX-UHFFFAOYSA-N", "67-64-1"),
        new("Acetonitrile",      "Solvent", "CC#N",                                 "C2H3N",       3,  0, 0, 1, 2,  23.79,  23.79, "WEVYAHXRMPXWCK-UHFFFAOYSA-N", "75-05-8"),
        new("DMSO",              "Solvent", "CS(=O)C",                              "C2H6OS",      4,  0, 0, 2, 2,  17.07,  36.28, "IAZDPXIOMUYVGZ-UHFFFAOYSA-N", "67-68-5"),
        new("DMF",               "Solvent", "CN(C)C=O",                             "C3H7NO",      5,  0, 0, 2, 3,  20.31,  20.31, "ZMXDDKWLCZADIW-UHFFFAOYSA-N", "68-12-2"),
        new("THF",               "Solvent", "C1CCOC1",                              "C4H8O",       5,  1, 0, 4, 4,   9.23,   9.23, "WYURNTSHIVDZCO-UHFFFAOYSA-N", "109-99-9"),
        new("Dichloromethane",   "Solvent", "ClCCl",                                "CH2Cl2",      3,  0, 0, 1, 1,   0.00,   0.00, "YMWUJEATGCHHMB-UHFFFAOYSA-N", "75-09-2"),
        new("Chloroform",        "Solvent", "ClC(Cl)Cl",                            "CHCl3",       4,  0, 0, 1, 1,   0.00,   0.00, "HEDRZPFGACZZDS-UHFFFAOYSA-N", "67-66-3"),
        new("Ethyl Acetate",     "Solvent", "CCOC(=O)C",                            "C4H8O2",      6,  0, 0, 3, 4,  26.30,  26.30, "XEKOWRVHYACXOJ-UHFFFAOYSA-N", "141-78-6"),
        new("Diethyl Ether",     "Solvent", "CCOCC",                                "C4H10O",      5,  0, 0, 4, 4,   9.23,   9.23, "RTZKZFJDLAIYFH-UHFFFAOYSA-N", "60-29-7"),
        new("Hexane",            "Solvent", "CCCCCC",                               "C6H14",       6,  0, 0, 6, 6,   0.00,   0.00, "VLKZOEOYAKHREP-UHFFFAOYSA-N", "110-54-3"),
        new("Cyclohexane",       "Solvent", "C1CCCCC1",                             "C6H12",       6,  1, 0, 6, 6,   0.00,   0.00, "XDTMQSROBMDMFD-UHFFFAOYSA-N", "110-82-7"),
        new("Benzene",           "Solvent", "c1ccccc1",                             "C6H6",        6,  1, 1, 0, 6,   0.00,   0.00, "UHOVQNZJYSORNB-UHFFFAOYSA-N", "71-43-2"),
        new("Toluene",           "Solvent", "Cc1ccccc1",                            "C7H8",        7,  1, 1, 1, 7,   0.00,   0.00, "YXFVVABEGXRONW-UHFFFAOYSA-N", "108-88-3"),
        new("Phenol",            "Reagent", "Oc1ccccc1",                            "C6H6O",       7,  1, 1, 0, 6,  20.23,  20.23, "ISWSIDIOOBJBQZ-UHFFFAOYSA-N", "108-95-2"),
        new("Aniline",           "Reagent", "Nc1ccccc1",                            "C6H7N",       7,  1, 1, 0, 6,  26.02,  26.02, "PAYRUJLWNCNPSJ-UHFFFAOYSA-N", "62-53-3"),
        new("Benzoic Acid",      "Reagent", "OC(=O)c1ccccc1",                       "C7H6O2",      9,  1, 1, 0, 7,  37.30,  37.30, "WPYMKLBDIGXBTP-UHFFFAOYSA-N", "65-85-0"),
        new("Salicylic Acid",    "Reagent", "Oc1ccccc1C(=O)O",                      "C7H6O3",     10,  1, 1, 0, 7,  57.53,  57.53, "YGSDEFSMJLZEOE-UHFFFAOYSA-N", "69-72-7"),
        new("Acetic Acid",       "Reagent", "CC(=O)O",                              "C2H4O2",      4,  0, 0, 1, 2,  37.30,  37.30, "QTBSBXVTEAMEQO-UHFFFAOYSA-N", "64-19-7"),
        new("Formic Acid",       "Reagent", "C(=O)O",                               "CH2O2",       3,  0, 0, 0, 1,  37.30,  37.30, "BDAGIHXWWSANSR-UHFFFAOYSA-N", "64-18-6"),
        new("Citric Acid",       "Reagent", "OC(=O)CC(O)(C(=O)O)CC(=O)O",           "C6H8O7",     13,  0, 0, 3, 6, 132.13, 132.13, "KRKNYBCHXYNGOX-UHFFFAOYSA-N", "77-92-9"),
        new("L-Ascorbic Acid",   "Reagent", "OC[C@H](O)[C@H]1OC(=O)C(O)=C1O",       "C6H8O6",     12,  1, 0, 3, 6, 107.22, 107.22, "CIWBSHSKHKDKBQ-JLAZNSOCSA-N", "50-81-7"),
        new("D-Glucose",         "Sugar",   "OC[C@H]1OC(O)[C@H](O)[C@@H](O)[C@@H]1O", "C6H12O6",  12,  1, 0, 6, 6, 110.38, 110.38, "WQZGKKKJIJFFOK-GASJEMHNSA-N", "50-99-7"),
        new("Urea",              "Reagent", "NC(N)=O",                              "CH4N2O",      4,  0, 0, 0, 1,  69.11,  69.11, "XSQUKJJJFZCRTK-UHFFFAOYSA-N", "57-13-6"),
        new("Pyridine",          "Solvent", "c1ccncc1",                             "C5H5N",       6,  1, 1, 0, 5,  12.89,  12.89, "JUJWROOIHBZHMG-UHFFFAOYSA-N", "110-86-1"),
        new("Triethylamine",     "Reagent", "CCN(CC)CC",                            "C6H15N",      7,  0, 0, 6, 6,   3.24,   3.24, "ZMANZCXQSJIPKH-UHFFFAOYSA-N", "121-44-8"),
        new("TFA",               "Reagent", "OC(=O)C(F)(F)F",                       "C2HF3O2",     7,  0, 0, 1, 2,  37.30,  37.30, "DTQVDTLACAAQTR-UHFFFAOYSA-N", "76-05-1"),
        new("Vanillin",          "Reagent", "COc1cc(C=O)ccc1O",                     "C8H8O3",     11,  1, 1, 1, 8,  46.53,  46.53, "MWOOGOJBHIARFG-UHFFFAOYSA-N", "121-33-5"),

        // ================= Heterocycles, Cages, Stereoisomers & Special Chemotypes =================
        new("Furan",             "Heterocycle", "c1ccoc1",                          "C4H4O",       5,  1, 1, 0, 4,  13.14,  13.14, "YLQBMQCUIZJEEH-UHFFFAOYSA-N", "110-00-9"),
        new("Pyrrole",           "Heterocycle", "c1cc[nH]c1",                       "C4H5N",       5,  1, 1, 0, 4,  15.79,  15.79, "KAESVJOAVNADME-UHFFFAOYSA-N", "109-97-7"),
        new("Thiophene",         "Heterocycle", "c1ccsc1",                          "C4H4S",       5,  1, 1, 0, 4,   0.00,  28.24, "YTPLMLYBLZKORZ-UHFFFAOYSA-N", "110-02-1"),
        new("Imidazole",         "Heterocycle", "c1c[nH]cn1",                       "C3H4N2",      5,  1, 1, 0, 3,  28.68,  28.68, "RAXXELZNTBOGNW-UHFFFAOYSA-N", "288-32-4"),
        new("Pyrazole",          "Heterocycle", "c1cc[nH]n1",                       "C3H4N2",      5,  1, 1, 0, 3,  28.68,  28.68, "WTKZEGDFNFYCGP-UHFFFAOYSA-N", "288-13-1"),
        new("Oxazole",           "Heterocycle", "c1cnco1",                          "C3H3NO",      5,  1, 1, 0, 3,  26.03,  26.03, "ZCQWOFVYLHDMMC-UHFFFAOYSA-N", "288-42-6"),
        new("Thiazole",          "Heterocycle", "c1cscn1",                          "C3H3NS",      5,  1, 1, 0, 3,  12.89,  41.13, "FZWLAAWBMGSTSO-UHFFFAOYSA-N", "288-47-1"),
        new("Pyrimidine",        "Heterocycle", "c1cncnc1",                         "C4H4N2",      6,  1, 1, 0, 4,  25.78,  25.78, "CZPWVGJYEJSRLH-UHFFFAOYSA-N", "289-95-2"),
        new("Pyrazine",          "Heterocycle", "c1cnccn1",                         "C4H4N2",      6,  1, 1, 0, 4,  25.78,  25.78, "KYQCOXFCLRTKLS-UHFFFAOYSA-N", "290-37-9"),
        new("Indole",            "Heterocycle", "c1ccc2[nH]ccc2c1",                 "C8H7N",       9,  2, 2, 0, 8,  15.79,  15.79, "SIKJAQJRHWYJAI-UHFFFAOYSA-N", "120-72-9"),
        new("Quinoline",         "Heterocycle", "c1ccc2ncccc2c1",                   "C9H7N",      10,  2, 2, 0, 9,  12.89,  12.89, "SMWDFEZZVXVKRB-UHFFFAOYSA-N", "91-22-5"),
        new("Isoquinoline",      "Heterocycle", "c1ccc2cnccc2c1",                   "C9H7N",      10,  2, 2, 0, 9,  12.89,  12.89, "AWJUIBRHMBBTKR-UHFFFAOYSA-N", "119-65-3"),
        new("Coumarin",          "Heterocycle", "O=c1ccc2ccccc2o1",                 "C9H6O2",     11,  2, 2, 0, 9,  30.21,  30.21, "ZYGHJZDHTFUPRJ-UHFFFAOYSA-N", "91-64-5"),
        new("Naphthalene",       "Aromatic",    "c1ccc2ccccc2c1",                   "C10H8",      10,  2, 2, 0, 10,  0.00,   0.00, "UFWIBTONFRDIAS-UHFFFAOYSA-N", "91-20-3"),
        new("Anthracene",        "Aromatic",    "c1ccc2cc3ccccc3cc2c1",             "C14H10",     14,  3, 3, 0, 14,  0.00,   0.00, "MWPLVEDNUUSJAV-UHFFFAOYSA-N", "120-12-7"),
        new("Biphenyl",          "Aromatic",    "c1ccc(-c2ccccc2)cc1",              "C12H10",     12,  2, 2, 0, 12,  0.00,   0.00, "ZUOUZKKEUPVFJK-UHFFFAOYSA-N", "92-52-4"),
        new("Cyclopropane",      "Cage",        "C1CC1",                            "C3H6",        3,  1, 0, 3, 3,   0.00,   0.00, "LVZWSLJZHVFIQJ-UHFFFAOYSA-N", "75-19-4"),
        new("Adamantane",        "Cage",        "C1C2CC3CC1CC(C2)C3",               "C10H16",     10,  4, 0, 10, 10, 0.00,   0.00, "ORILYTVJVMAKLC-UHFFFAOYSA-N", "281-23-2"),
        new("Cubane",            "Cage",        "C12C3C4C1C5C2C3C45",               "C8H8",        8,  6, 0, 8, 8,   0.00,   0.00, "TXWRERCHRDBNLG-UHFFFAOYSA-N", "277-10-1"),
        new("Spiro[4.5]decane",  "Cage",        "C1CCC2(C1)CCCCC2",                 "C10H18",     10,  2, 0, 10, 10, 0.00,   0.00, "CTDQAGUNKPRERK-UHFFFAOYSA-N", "176-63-6"),
        new("Maleic Acid (Z)",   "Stereo",      @"O=C(O)\C=C/C(=O)O",               "C4H4O4",      8,  0, 0, 0, 4,  74.60,  74.60, "VZCYOOQTPOCHFL-UPHRSURJSA-N", "110-16-7"),
        new("Fumaric Acid (E)",  "Stereo",      @"O=C(O)/C=C/C(=O)O",               "C4H4O4",      8,  0, 0, 0, 4,  74.60,  74.60, "VZCYOOQTPOCHFL-OWOJBTEDSA-N", "110-17-8"),
        new("(S)-Lactic Acid",   "Stereo",      "C[C@H](O)C(=O)O",                  "C3H6O3",      6,  0, 0, 2, 3,  57.53,  57.53, "JVTAAEKCZFNVCJ-REOHCLBHSA-N", "79-33-4"),
        new("(R)-Lactic Acid",   "Stereo",      "C[C@@H](O)C(=O)O",                 "C3H6O3",      6,  0, 0, 2, 3,  57.53,  57.53, "JVTAAEKCZFNVCJ-UWTATZPHSA-N", "10326-41-7"),
        new("Glyphosate",        "Phosphorus",  "OC(=O)CNCP(=O)(O)O",               "C3H8NO5P",   10,  0, 0, 2, 3, 106.86, 116.67, "XDDAORKBJWWYJS-UHFFFAOYSA-N", "1071-83-6"),
        new("Phosphoric Acid",   "Inorganic",   "OP(=O)(O)O",                       "H3O4P",       5,  0, 0, 0, 0,  77.76,  87.57, "NBIIXXVUZAFLBC-UHFFFAOYSA-N", "7664-38-2"),
        new("Trimethylsilanol",  "Metalloid",   "C[Si](C)(C)O",                     "C3H10OSi",    5,  0, 0, 3, 3,  20.23,  20.23, "AAPLIUHOKVUFCC-UHFFFAOYSA-N", "1066-40-6"),
        new("Ebselen",           "Metalloid",   "O=c1c2ccccc2[se]n1-c1ccccc1",      "C13H9NOSe",  16,  3, 3, 0, 13, 22.00,  22.00, null, "60940-34-3", false),
        new("TEMPO",             "Radical",     "CC1(C)CCCC(C)(C)N1[O]",            "C9H18NO",    11,  1, 0, 9, 9,  23.14,  23.14, "QYTDEUPAUMOIOP-UHFFFAOYSA-N", "2564-83-2"),
        new("Sodium Chloride",   "Salt",        "[Na+].[Cl-]",                      "ClNa",        2,  0, 0, 0, 0,   0.00,   0.00, "FAPWRFPIFSIZLT-UHFFFAOYSA-M", "7647-14-5"),
        new("Sodium Acetate",    "Salt",        "[Na+].CC(=O)[O-]",                 "C2H3NaO2",    5,  0, 0, 1, 2,  40.13,  40.13, "VMHLLURERBWHNL-UHFFFAOYSA-M", "127-09-3", false),
        new("Metformin HCl",     "Salt",        "CN(C)C(=N)NC(=N)N.Cl",             "C4H12ClN5",  10,  0, 0, 2, 4,  88.99,  88.99, "OETHQSJEHLVLGH-UHFFFAOYSA-N", "1115-70-4"),
        new("Nitroglycerin",     "Nitro",       "O=[N+]([O-])OCC(CO[N+](=O)[O-])O[N+](=O)[O-]", "C3H5N3O9", 15, 0, 0, 3, 3, 157.11, 157.11, "SNIOPGDIGTZGOP-UHFFFAOYSA-N", "55-63-0")
    ];
}
