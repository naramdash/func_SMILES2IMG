# All 33 Excel Functions

Every **`func_SMILES2IMG`** formula follows a unified **`=<INPUT>2<OUTPUT>`** design with **strict notation isolation**: pick the prefix matching your **input** (`SMILES`, `INCHI`, or `NAME`) and the suffix matching the **cell output** you need—with **full parity across `SMILES` and `INCHI` inputs**.

::: tip Two Shared Pipelines Across All 33 Functions
* **Structure Image Output (`6` functions):** `=SMILES2IMG`, `=INCHI2IMG`, and `=NAME2IMG` (plus their 3 `.FLOAT` equivalents) share the identical **3-argument signature** `(input, [style], [highlight])` and the same pure EPAM Indigo renderer. `SMILES2*` strictly accepts SMILES (including `>>` reactions on `SMILES2IMG*`) and `INCHI2*` strictly accepts IUPAC `InChI=1S/...` strings—returning `#VALUE!` on format mismatch or invalid `[style]`/`[highlight]` syntax.
* **Scalar Output (`27` functions):** Property, 3D complexity, stereochemistry-aware SMARTS match, and identifier conversion functions execute on native Clang-compiled **RDKit `2026.09.3`** + **IUPAC InChI `1.07.3`** and return native Excel numbers, booleans (`TRUE`/`FALSE`), or strings—ready for `IF`, `FILTER`, `SORT`, `XLOOKUP`, and stoichiometry math (`MW × mmol`).
:::

## ⭐ Top 5 Ready-to-Copy Formulas

Click **Copy All** and paste into cell **`A1`** to populate inputs (`A2:A5`) alongside live formulas (`B2:B6`), or copy any row individually (on Excel 2016–2021, append **`.FLOAT`** to `...2IMG` functions):

<FormulaTable
  title="Top 5 Ready-to-Copy Lab Sheet"
  :columns='["SMILES / Input", "Formula"]'
  :rows='[
    { input: "CCO", formula: "=SMILES2IMG(A2)", desc: "2D IUPAC color structure from SMILES in A2", out: "2D Ethanol" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2IMG(A3, \"theme=bw\")", desc: "ACS journal monochrome B&W structure from A3", out: "B&W Aspirin" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2MW(A4)", desc: "Molecular weight in g/mol (offline)", out: "180.16" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2TPSA(A5)", desc: "Topological Polar Surface Area (offline)", out: "63.60" },
    { input: "", formula: "=NAME2IMG(\"Aspirin\")", desc: "Standalone 2D structure from name or CAS #", out: "2D Aspirin" }
  ]'
/>

## 🗺️ Guide Map by Category

| Sidebar Category | Included Functions (`33` Total) | Pages |
| :--- | :--- | :--- |
| **Structure Images (`6`)** | `SMILES2IMG`, `INCHI2IMG`, `NAME2IMG` (+ 3 `.FLOAT`) | [SMILES, InChI](/excel/structures) · [Names, Solvents, CAS](/excel/name-cas) · [Reaction SMILES](/excel/reactions) · [Styles & Highlights](/excel/styles-reactions) |
| **Core & Name (`8`)** | `SMILES2*`, `INCHI2*` × (`NAME`, `FORMULA`, `MW`, `EXACTMASS`) | [Formula, MW, Exact Mass](/excel/properties) |
| **LogP, TPSA & 3D (`12`)** | `SMILES2*`, `INCHI2*` × (`LOGP`, `TPSA`, `HEAVY`, `RINGS`, `AROMATIC`, `FSP3`) | [LogP, TPSA & 3D](/excel/lipinski-adme) |
| **SAR Search (`2`)** | `SMILES.MATCH`, `INCHI.MATCH` | [Substructure Search](/excel/sar) |
| **Identifier Conversions (`5`)** | `NAME2SMILES`, `INCHI2SMILES`, `SMILES2INCHI`, `SMILES2INCHIKEY`, `INCHI2INCHIKEY` | [Identifier Conversion](/excel/data-sdf) |

## 1. Structure Image Functions (`6`)

All 3 input formats share `(input, [style], [highlight])` ([SMILES, InChI](/excel/structures) · [Names, Solvents, CAS](/excel/name-cas) · [Reaction SMILES](/excel/reactions)):

| Input Notation (`Arg 1`) | Microsoft 365 / Excel 2024+ | Excel 2016–2021 | Example |
| :--- | :--- | :--- | :--- |
| **Strict SMILES / Reaction (`>>`)** | `=SMILES2IMG(cell, [style], [highlight])` | `=SMILES2IMG.FLOAT(...)` | `=SMILES2IMG(A2)` |
| **Strict IUPAC InChI** | `=INCHI2IMG(cell, [style], [highlight])` | `=INCHI2IMG.FLOAT(...)` | `=INCHI2IMG(A2)` |
| **Name or CAS #** | `=NAME2IMG(name_or_cas, [style], [highlight])` | `=NAME2IMG.FLOAT(...)` | `=NAME2IMG("Aspirin")` |

::: tip Quick Syntax Notes
* **Minimal Call:** Only the 1st argument is required: `=SMILES2IMG(A2)`.
* **Pure `key=value` `[style]` (Arg 2):** Space-separated canonical keys only (e.g., `=SMILES2IMG(A2, "theme=bw label=stereo rot=90")`). Bare flags or unknown options return `#VALUE!`.
* **Dedicated `[highlight]` (Arg 3):** Pass a SMARTS/SMILES string or cell reference directly—no `"hl:" &` needed: `=SMILES2IMG(A2, , $B$3)` or `=SMILES2IMG(A2, "theme=bw", "c1ccccc1 C(=O)O")`.
* **Rich Multi-Step Reaction Diagrams:** Excel formulas strictly validate SMILES/InChI inputs; for multi-step diagrams with text annotations, custom arrow styles, or free 2D canvas layouts, use **Word** or **PowerPoint** (which store lossless Ketcher KET invisibly in document metadata).
:::

## 2. Formula, MW, Exact Mass, Name (`8`)

All mass/formula calculations run **100% locally offline** via native RDKit `2026.09.3`. `*2NAME` (`=SMILES2NAME`, `=INCHI2NAME`) resolves the built-in 115-compound catalog and 30-day local cache offline, and queries PubChem only when **`[SMILES]` ➔ `[Online Lookup]`** is **`ON`** ([Formula, MW, Exact Mass](/excel/properties)):

| Output | SMILES Input | InChI Input | Type | Aspirin (`A2`) |
| :--- | :--- | :--- | :---: | :--- |
| **Substance Name** | `=SMILES2NAME(A2)` | `=INCHI2NAME(A2)` | `String` | `"Aspirin"` |
| **Chemical Formula (Hill)** | `=SMILES2FORMULA(A2)` | `=INCHI2FORMULA(A2)` | `String` | `"C9H8O4"` |
| **Molecular Weight (MW)** | `=SMILES2MW(A2)` | `=INCHI2MW(A2)` | `Double` | `180.16` |
| **Monoisotopic Exact Mass** | `=SMILES2EXACTMASS(A2)` | `=INCHI2EXACTMASS(A2)` | `Double` | `180.0423` |

## 3. LogP, TPSA & 3D Structural Complexity (`12`)

Full parity across strict SMILES and InChI inputs ([LogP, TPSA & 3D](/excel/lipinski-adme)):

| Descriptor | SMILES Formula | InChI Formula | Type | Aspirin |
| :--- | :--- | :--- | :---: | :---: |
| **LogP (Crippen)** | `=SMILES2LOGP(A2)` | `=INCHI2LOGP(A2)` | `Double` | `1.31` |
| **TPSA (Å²)** | `=SMILES2TPSA(A2, [include_sp])` | `=INCHI2TPSA(A2, [include_sp])` | `Double` | `63.60` |
| **Heavy Atoms** | `=SMILES2HEAVY(A2)` | `=INCHI2HEAVY(A2)` | `Integer` | `13` |
| **Total Rings (SymmSSSR)** | `=SMILES2RINGS(A2)` | `=INCHI2RINGS(A2)` | `Integer` | `1` |
| **Aromatic Rings** | `=SMILES2AROMATIC(A2)` | `=INCHI2AROMATIC(A2)` | `Integer` | `1` |
| **Fraction Csp³ (Fsp³)** | `=SMILES2FSP3(A2)` | `=INCHI2FSP3(A2)` | `Double` | `0.11` |

## 4. Substructure Search (`2`)

Both SMILES and InChI support stereochemistry-aware SMILES and SMARTS substructure queries directly ([Substructure Search](/excel/sar)):

| Output | SMILES Formula | InChI Formula | Type | Result |
| :--- | :--- | :--- | :---: | :---: |
| **Substructure Match** | `=SMILES.MATCH(target, "query")` | `=INCHI.MATCH(inchi, "query")` | `Boolean` | `TRUE` / `FALSE` |

## 5. Identifier Conversions (`5`)

Standardize Chemical Name, CAS #, Canonical SMILES, IUPAC InChI, and 27-character InChIKey ([Identifier Conversion](/excel/data-sdf)):

| Conversion | Formula | Type | Example Output |
| :--- | :--- | :---: | :--- |
| **Name or CAS # ➔ SMILES** | `=NAME2SMILES("50-78-2")` / `=NAME2SMILES("Aspirin")` | `String` | `"CC(=O)Oc1ccccc1C(=O)O"` |
| **InChI ➔ Canonical SMILES** | `=INCHI2SMILES(A2)` | `String` | `"CC(=O)Oc1ccccc1C(=O)O"` |
| **SMILES ➔ Standard InChI** | `=SMILES2INCHI(A2)` | `String` | `"InChI=1S/C9H8O4/..."` |
| **SMILES / InChI ➔ InChIKey** | `=SMILES2INCHIKEY(A2)` · `=INCHI2INCHIKEY(A2)` | `String` | `"BSYNRYMUTXBXSQ-UHFFFAOYSA-N"` |

## 6. Shared `[style]` (9 Canonical Keys) & `[highlight]` Spec

All 6 `...2IMG` and `...2IMG.FLOAT` functions share these exact space-separated `key=value` options in Arg 2 (`[style]`) and SMARTS query in Arg 3 (`[highlight]`) ([Styles & Highlights](/excel/styles-reactions)):

<FeatureMedia id="excel-style-matrix" />

| Key / Arg | Accepted Values | Default | Effect |
| :--- | :--- | :--- | :--- |
| **`theme=`** | `color` \| `bw` \| `dark` | `color` | IUPAC color, ACS monochrome B&W, or Dark Mode (white bonds + heteroatoms; pure white monochrome is `theme=bw ink=white`) |
| **`bg=`** | `trans` \| CSS color \| `#RGB` / `#RRGGBB` | `trans` | Transparent canvas or solid background fill (`bg=white`, `bg=#1E293B`) |
| **`ink=`** | CSS color \| `#RGB` / `#RRGGBB` | *(by theme)* | Custom bond/carbon ink color (`ink=#1E40AF`, `ink=white`) |
| **`hl-color=`** | CSS color \| `#RGB` / `#RRGGBB` | Indigo red | Custom highlight color for `[highlight]` matches (`hl-color=#2563EB`) |
| **`label=`** | Comma-list of `num`, `stereo`, `h`, `all-c` | *(none)* | Atom numbers, CIP *R/S*/*E/Z*, explicit `-H`, explicit `C` (repeated `label=` merges as union) |
| **`weight=`** | `thin` \| `normal` \| `bold` | `normal` | Bond stroke thickness |
| **`size=`** | `compact` \| `normal` \| `hd` | `normal` | Output rendering resolution (`48` / `80` / `120` px bond length) |
| **`rot=`** | Angle `-3600`..`3600` (e.g. `90`, `-45`) | `0` | Rigid planar clockwise rotation (preserves *R/S* stereochemistry) |
| **`align=`** | SMILES / SMARTS scaffold | *(none)* | Rigid-body 2D scaffold alignment across SAR series (case-sensitive; preserves *R/S*) |
| **Arg 3 `[highlight]`** | Space-separated SMARTS / cell ref | *(none)* | Highlights matching atoms/bonds across one or multiple queries (`=SMILES2IMG(A2, , $B$3)`) |

## 7. Status & Error Code Quick Reference

| Code | Meaning | Resolution |
| :---: | :--- | :--- |
| **`#N/A`** | `Online Lookup` is `OFF` (default) for an unlisted compound name, compound not found on PubChem (`*2NAME`, `NAME2*`), transition-metal/organometallic `LogP`/`TPSA` guardrail, or uncomputable property/conversion. | For unlisted names, click **`[SMILES]` ➔ `[Online Lookup]`** (`ON`) to auto-recalculate `#N/A` name cells; otherwise check spelling or input type (e.g., reaction, R-group `*`, or transition-metal complex on Crippen `LogP`/Ertl `TPSA`). *(`...2IMG` formulas stay briefly blank while queued rendering completes.)* |
| **`#VALUE!`** | Syntax error, invalid `[style]` / `[highlight]` / `align=` syntax, non-SMILES (e.g., InChI/KET/CDXML) passed to `SMILES2*`/`SMILES.MATCH`, non-InChI passed to `INCHI2*`/`INCHI.MATCH`, non-boolean `include_sp` on `*2TPSA`, or empty cell. | Use space-separated `key=value` options in `[style]`, match the formula prefix to your input (`=SMILES2*` for SMILES, `=INCHI2*` for InChI), or open **`[SMILES]` ➔ `[Diagnostics]` ➔ `Show Diagnostics Log`** to inspect the exact message. |
