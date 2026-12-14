using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using System.Threading;
using Smiles2Img.Rendering;

namespace Smiles2Img.Network;

/// <summary>
/// Pure offline 115-compound bidirectional chemical catalog (SMILES &lt;-&gt; Common Name / IUPAC / Alias / CAS)
/// and mathematical CAS Registry Number checksum validator. Zero network or disk I/O dependencies.
/// </summary>
public static class OfflineCompoundCatalog
{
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
    private static readonly CatalogEntry[] Entries =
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

    private static readonly Dictionary<string, (string CompoundName, string IupacName)> SmilesToCompound;
    private static readonly Dictionary<string, string> SmilesToCas;
    private static readonly Dictionary<string, string> NameOrCasToSmiles;
    private static readonly Dictionary<string, string> NameToCas;
    private static readonly Dictionary<string, CatalogEntry> CasToEntry;
    private static readonly Lazy<(Dictionary<string, (string CompoundName, string IupacName)> Compounds, Dictionary<string, string> CasNumbers)> CanonicalSmilesMaps =
        new(BuildCanonicalMaps, LazyThreadSafetyMode.ExecutionAndPublication);

    static OfflineCompoundCatalog()
    {
        SmilesToCompound = new Dictionary<string, (string, string)>(Entries.Length * 2, StringComparer.Ordinal);
        SmilesToCas = new Dictionary<string, string>(Entries.Length * 2, StringComparer.Ordinal);
        NameOrCasToSmiles = new Dictionary<string, string>(Entries.Length * 4, StringComparer.OrdinalIgnoreCase);
        NameToCas = new Dictionary<string, string>(Entries.Length * 3, StringComparer.OrdinalIgnoreCase);
        CasToEntry = new Dictionary<string, CatalogEntry>(Entries.Length * 2, StringComparer.OrdinalIgnoreCase);

        foreach (var entry in Entries)
        {
            var pair = (entry.CommonName, entry.IupacName);
            SmilesToCompound[entry.Smiles] = pair;
            if (!string.IsNullOrWhiteSpace(entry.Cas))
                SmilesToCas[entry.Smiles] = entry.Cas!;

            foreach (var alt in entry.AltSmiles)
            {
                SmilesToCompound[alt] = pair;
                if (!string.IsNullOrWhiteSpace(entry.Cas))
                    SmilesToCas[alt] = entry.Cas!;
            }

            NameOrCasToSmiles[entry.CommonName] = entry.Smiles;
            if (!string.IsNullOrWhiteSpace(entry.IupacName) && !NameOrCasToSmiles.ContainsKey(entry.IupacName))
                NameOrCasToSmiles[entry.IupacName] = entry.Smiles;

            if (!string.IsNullOrWhiteSpace(entry.Cas))
            {
                var cas = entry.Cas!;
                NameOrCasToSmiles[cas] = entry.Smiles;
                CasToEntry[cas] = entry;
                NameToCas[entry.CommonName] = cas;
                if (!string.IsNullOrWhiteSpace(entry.IupacName) && !NameToCas.ContainsKey(entry.IupacName))
                    NameToCas[entry.IupacName] = cas;
            }

            foreach (var alias in entry.Aliases)
            {
                NameOrCasToSmiles[alias] = entry.Smiles;
                if (IsValidCasNumber(alias))
                {
                    if (!CasToEntry.ContainsKey(alias))
                        CasToEntry[alias] = entry;
                }
                else if (!string.IsNullOrWhiteSpace(entry.Cas) && !NameToCas.ContainsKey(alias))
                {
                    NameToCas[alias] = entry.Cas!;
                }
            }
        }
    }

    private static (Dictionary<string, (string CompoundName, string IupacName)> Compounds, Dictionary<string, string> CasNumbers) BuildCanonicalMaps()
    {
        var compounds = new Dictionary<string, (string CompoundName, string IupacName)>(Entries.Length * 2, StringComparer.Ordinal);
        var casMap = new Dictionary<string, string>(Entries.Length * 2, StringComparer.Ordinal);
        foreach (var entry in Entries)
        {
            var pair = (entry.CommonName, entry.IupacName);
            var rawCan = StructureConverter.TryConvertToSmiles(entry.Smiles);
            if (!string.IsNullOrWhiteSpace(rawCan))
            {
                compounds[rawCan!] = pair;
                if (!string.IsNullOrWhiteSpace(entry.Cas))
                    casMap[rawCan!] = entry.Cas!;
            }
            var aromCan = StructureConverter.TryGetAromatizedCanonicalSmiles(entry.Smiles);
            if (!string.IsNullOrWhiteSpace(aromCan))
            {
                compounds[aromCan!] = pair;
                if (!string.IsNullOrWhiteSpace(entry.Cas))
                    casMap[aromCan!] = entry.Cas!;
            }
        }
        return (compounds, casMap);
    }

    public static IEnumerable<string> NameOrCasKeys => NameOrCasToSmiles.Keys;
    public static IEnumerable<string> SmilesKeys => SmilesToCompound.Keys;
    public static IEnumerable<string> CasKeys => CasToEntry.Keys;

    public static bool TryResolveSmiles(string smiles, out (string CompoundName, string IupacName) result)
    {
        if (SmilesToCompound.TryGetValue(smiles, out result))
            return true;
        if (CanonicalSmilesMaps.Value.Compounds.TryGetValue(smiles, out result))
            return true;
        result = default;
        return false;
    }

    public static bool TryResolveSmilesToCas(string smiles, out string cas)
    {
        if (SmilesToCas.TryGetValue(smiles, out cas!))
            return true;
        if (CanonicalSmilesMaps.Value.CasNumbers.TryGetValue(smiles, out cas!))
            return true;
        cas = "";
        return false;
    }

    public static bool TryResolveNameOrCas(string query, out string smiles)
        => NameOrCasToSmiles.TryGetValue(query, out smiles!);

    public static bool TryResolveCasToSmiles(string cas, out string smiles)
    {
        if (IsValidCasNumber(cas) && CasToEntry.TryGetValue(cas.Trim(), out var entry))
        {
            smiles = entry.Smiles;
            return true;
        }
        smiles = "";
        return false;
    }

    public static bool TryResolveCasToCompound(string cas, out (string CompoundName, string IupacName) result)
    {
        if (IsValidCasNumber(cas) && CasToEntry.TryGetValue(cas.Trim(), out var entry))
        {
            result = (entry.CommonName, entry.IupacName);
            return true;
        }
        result = default;
        return false;
    }

    public static bool TryResolveNameToCas(string name, out string cas)
        => NameToCas.TryGetValue(name, out cas!);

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
}
