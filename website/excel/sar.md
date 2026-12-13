# Substructure Search (SAR & SMARTS)

Output native Excel **`TRUE` / `FALSE` filter flags** on SMILES targets (**`=SMILES.MATCH`**), and visually highlight matching atoms and bonds inside rendered structures via the dedicated 3rd **`[highlight]`** argument.

<FormulaTable
  title="SAR Substructure & Highlight Sheet"
  :columns='["Target", "Query", "Formula"]'
  :rows='[
    { cells: ["CC(=O)Oc1ccccc1C(=O)O", "c1ccccc1", "=SMILES.MATCH(A2, $B$2)"], desc: "Boolean SMARTS substructure match (benzene)", out: "TRUE" },
    { cells: ["InChI=1S/C9H8O4/c1-6(10)13-8-5-3-2-4-7(8)9(11)12/h2-5H,1H3,(H,11,12)", "", "=SMILES.MATCH(INCHI2SMILES(A3), $B$2)"], desc: "Bridge IUPAC InChI via INCHI2SMILES before SMARTS screening", out: "TRUE" },
    { cells: ["CC(=O)Oc1ccccc1C(=O)O", "", "=SMILES2IMG(A4, , $B$2)"], desc: "Visually highlight matching substructure atoms (3rd arg)", out: "Highlighted 2D" }
  ]'
/>

<FeatureMedia id="excel-sar-screening" />

## 1. Dynamic Query Cell Pattern (Interactive SAR Dashboard)

Instead of hardcoding a SMARTS pattern in every row, place your query motif in a single header cell (e.g., `$B$3`) and reference it directly across your table—no string concatenation required:

| Column Purpose | Formula Referencing `$B$3` | What Happens When You Edit `$B$3` |
| :--- | :--- | :--- |
| **SMILES Substructure Match (`TRUE`/`FALSE`)** | `=SMILES.MATCH(A6, $B$3)` | Flags every SMILES row containing the new query motif |
| **InChI Bridge Match (`TRUE`/`FALSE`)** | `=SMILES.MATCH(INCHI2SMILES(A6), $B$3)` | Converts an InChI column via `=INCHI2SMILES()` before SMARTS screening *(note: `InChI=1S` mobile-H may shift secondary amides to imidic acid tautomers)* |
| **Highlighted Structure Image** | `=SMILES2IMG(A6, , $B$3)` | Colors the matching substructure atoms and bonds inside every cell image *(blank `$B$3` renders with no highlight)* |

Combine `=SMILES.MATCH` with exact physicochemical thresholds to prioritize drug-like hits containing your required pharmacophore:

```text
=IF(AND(SMILES2MW(A2)<=500, SMILES2LOGP(A2)<=4, SMILES.MATCH(A2, "c1ccncc1")), "Priority Lead", "Exclude")
```

::: info SMARTS Matching Convention (RDKit `2026.09.3`, Stereochemistry-Aware)
`=SMILES.MATCH` evaluates standard Daylight/RDKit **SMARTS** (including recursive `$(...)` patterns, heteroatom neighbor primitives `Z`/`z`, tetrahedral *R/S* chirality, and alkene *E/Z* double-bond geometry with `useChirality=true`) on strict `SMILES` targets. Uppercase `C` / `N` match aliphatic atoms and lowercase `c` / `n` match aromatic atoms; use atomic numbers (`[#6]`, `[#7]`) when matching either. Target aromaticity is sanitized under RDKit's standard model so Kekule and lowercase aromatic SMILES match identically. *(Visual `[highlight]` rendering inside `...2IMG` runs via EPAM Indigo, supports space-separated multi-query unions, custom `hl-color=` in `[style]`, and returns `#VALUE!` on malformed SMARTS.)*
:::

## 2. Copy-Ready Dictionary: 12 Common Functional Group SMARTS

Use these standard SMILES/SMARTS patterns with `=SMILES.MATCH` or as the 3rd `[highlight]` argument across your spreadsheets:

| Functional Group / Ring | SMARTS Pattern | Substructure Match (`TRUE` / `FALSE`) | Highlighted Structure Formula |
| :--- | :--- | :--- | :--- |
| **Benzene Ring (Aromatic)** | `c1ccccc1` | `=SMILES.MATCH(A2, "c1ccccc1")` | `=SMILES2IMG(A2, , "c1ccccc1")` |
| **Pyridine Ring** | `c1ccncc1` | `=SMILES.MATCH(A2, "c1ccncc1")` | `=SMILES2IMG(A2, , "c1ccncc1")` |
| **Carboxylic Acid (`-COOH`)** | `C(=O)[OH]` | `=SMILES.MATCH(A2, "C(=O)[OH]")` | `=SMILES2IMG(A2, , "C(=O)[OH]")` |
| **Ester (`-COO-`)** | `C(=O)O[#6]` | `=SMILES.MATCH(A2, "C(=O)O[#6]")` | `=SMILES2IMG(A2, , "C(=O)O[#6]")` |
| **Amide (`-CONH-`)** | `C(=O)N` | `=SMILES.MATCH(A2, "C(=O)N")` | `=SMILES2IMG(A2, , "C(=O)N")` |
| **Sulfonamide (`-SO₂NH-`)** | `S(=O)(=O)N` | `=SMILES.MATCH(A2, "S(=O)(=O)N")` | `=SMILES2IMG(A2, , "S(=O)(=O)N")` |
| **Ketone (`-C(=O)-`)** | `[#6]C(=O)[#6]` | `=SMILES.MATCH(A2, "[#6]C(=O)[#6]")` | `=SMILES2IMG(A2, , "[#6]C(=O)[#6]")` |
| **Aldehyde (`-CHO`)** | `[CX3H1](=O)` | `=SMILES.MATCH(A2, "[CX3H1](=O)")` | `=SMILES2IMG(A2, , "[CX3H1](=O)")` |
| **Phenol (Aromatic `-OH`)** | `c1ccccc1[OH]` | `=SMILES.MATCH(A2, "c1ccccc1[OH]")` | `=SMILES2IMG(A2, , "c1ccccc1[OH]")` |
| **Nitro Group (`-NO₂`)** | `[N+](=O)[O-]` | `=SMILES.MATCH(A2, "[N+](=O)[O-]")` | `=SMILES2IMG(A2, , "[N+](=O)[O-]")` |
| **Any Halogen (`F, Cl, Br, I`)** | `[F,Cl,Br,I]` | `=SMILES.MATCH(A2, "[F,Cl,Br,I]")` | `=SMILES2IMG(A2, , "[F,Cl,Br,I]")` |
| **Trifluoromethyl (`-CF₃`)** | `C(F)(F)F` | `=SMILES.MATCH(A2, "C(F)(F)F")` | `=SMILES2IMG(A2, , "C(F)(F)F")` |

## Related Guides

- [**Identifier Conversion**](/excel/data-sdf) — Standardize Name/CAS/SMILES/InChI/InChIKey strings and deduplicate compound tables
- [**LogP, TPSA & 3D**](/excel/lipinski-adme) — Pair SAR scaffold filters with LogP, TPSA, and Fsp3 cutoffs
- [**Styles & Highlights**](/excel/styles-reactions) — Combine `[highlight]` with `theme=bw`, `hl-color=`, `label=num`, and `theme=dark`
