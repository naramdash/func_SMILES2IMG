# All 22 Excel Functions

Every **`func_SMILES2IMG`** formula follows a clean **`=<INPUT>2<OUTPUT>`** design centered on **SMILES as the single rendering and calculation engine**, paired with lightweight **Name**, **CAS**, and **InChI** bridges (`=NAME2SMILES`, `=SMILES2NAME`, `=CAS2SMILES`, `=SMILES2CAS`, `=CAS2NAME`, `=NAME2CAS`, `=INCHI2SMILES`, `=INCHI2INCHIKEY`).

::: tip Two Shared Pipelines Across All 22 Functions
* **Structure Image Output (`2` functions):** `=SMILES2IMG` (and `=SMILES2IMG.FLOAT` for Excel 2016–2021) share the identical **3-argument signature** `(smiles, [style], [highlight])` and the same pure EPAM Indigo renderer. They strictly accept SMILES (including `>>` reactions)—returning `#VALUE!` on format mismatch or invalid `[style]`/`[highlight]` syntax. External Name, CAS Registry Number, and IUPAC InChI columns bridge cleanly via `=SMILES2IMG(NAME2SMILES(A2))`, `=SMILES2IMG(CAS2SMILES(A2))`, and `=SMILES2IMG(INCHI2SMILES(A2))`.
* **Scalar Output (`20` functions):** Property, 3D complexity, stereochemistry-aware SMARTS match, and Name/CAS/InChI identifier bridge functions execute on native Clang-compiled **RDKit `2026.09.3`** + **IUPAC InChI `1.07.3`** (plus built-in 115-compound catalog / opt-in PubChem for `NAME*`/`CAS*`) and return native Excel numbers, booleans (`TRUE`/`FALSE`), or strings—ready for `IF`, `FILTER`, `SORT`, `XLOOKUP`, and stoichiometry math (`MW × mmol`).
:::

## ⭐ Top 5 Ready-to-Copy Formulas

Click **Copy All** and paste into cell **`A1`** to populate inputs (`A2:A5`) alongside live formulas (`B2:B6`), or copy any row individually (on Excel 2016–2021, append **`.FLOAT`** to `=SMILES2IMG`):

<FormulaTable
  title="Top 5 Ready-to-Copy Lab Sheet"
  :columns='["SMILES / Input", "Formula"]'
  :rows='[
    { input: "CCO", formula: "=SMILES2IMG(A2)", desc: "2D IUPAC color structure from SMILES in A2", out: "2D Ethanol" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2IMG(A3, \"theme=bw\")", desc: "ACS journal monochrome B&W structure from A3", out: "B&W Aspirin" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2MW(A4)", desc: "Molecular weight in g/mol (offline)", out: "180.16" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2TPSA(A5)", desc: "Topological Polar Surface Area (offline)", out: "63.60" },
    { input: "", formula: "=SMILES2IMG(NAME2SMILES(\"Aspirin\"))", desc: "Standalone 2D structure from name or CAS # via bridge", out: "2D Aspirin" }
  ]'
/>

## 🗺️ Guide Map by Category

| Sidebar Category | Included Functions (`22` Total) | Pages |
| :--- | :--- | :--- |
| **Structure Images (`2`)** | `SMILES2IMG`, `SMILES2IMG.FLOAT` | [SMILES & InChI Bridge](/excel/structures) · [Names, Solvents, CAS](/excel/name-cas) · [Reaction SMILES](/excel/reactions) · [Styles & Highlights](/excel/styles-reactions) |
| **Core & Name (`4`)** | `SMILES2NAME`, `SMILES2FORMULA`, `SMILES2MW`, `SMILES2EXACTMASS` | [Formula, MW, Exact Mass](/excel/properties) |
| **LogP, TPSA & 3D (`6`)** | `SMILES2LOGP`, `SMILES2TPSA`, `SMILES2HEAVY`, `SMILES2RINGS`, `SMILES2AROMATIC`, `SMILES2FSP3` | [LogP, TPSA & 3D](/excel/lipinski-adme) |
| **SAR Search (`1`)** | `SMILES.MATCH` | [Substructure Search](/excel/sar) |
| **Identifier Bridges (`9`)** | `NAME2SMILES`, `CAS2SMILES`, `SMILES2CAS`, `CAS2NAME`, `NAME2CAS`, `SMILES2INCHI`, `SMILES2INCHIKEY`, `INCHI2SMILES`, `INCHI2INCHIKEY` | [Identifier Conversion](/excel/data-sdf) |

## 1. Structure Image Functions (`2`)

Both image functions share `(smiles, [style], [highlight])` ([SMILES & InChI Bridge](/excel/structures) · [Names, Solvents, CAS](/excel/name-cas) · [Reaction SMILES](/excel/reactions)):

| Input Notation (`Arg 1`) | Microsoft 365 / Excel 2024+ | Excel 2016–2021 | Example |
| :--- | :--- | :--- | :--- |
| **Strict SMILES / Reaction (`>>`)** | `=SMILES2IMG(cell, [style], [highlight])` | `=SMILES2IMG.FLOAT(...)` | `=SMILES2IMG(A2)` |
| **Chemical Name (via Bridge)** | `=SMILES2IMG(NAME2SMILES(cell), [style], [highlight])` | `=SMILES2IMG.FLOAT(NAME2SMILES(cell), ...)` | `=SMILES2IMG(NAME2SMILES("Aspirin"))` |
| **CAS Registry # (via Bridge)** | `=SMILES2IMG(CAS2SMILES(cell), [style], [highlight])` | `=SMILES2IMG.FLOAT(CAS2SMILES(cell), ...)` | `=SMILES2IMG(CAS2SMILES("50-78-2"))` |
| **IUPAC InChI (via Bridge)** | `=SMILES2IMG(INCHI2SMILES(cell), [style], [highlight])` | `=SMILES2IMG.FLOAT(INCHI2SMILES(cell), ...)` | `=SMILES2IMG(INCHI2SMILES(A2))` |

::: tip Quick Syntax Notes
* **Minimal Call:** Only the 1st argument is required: `=SMILES2IMG(A2)`.
* **Pure `key=value` `[style]` (Arg 2):** Space-separated 13 canonical keys only (e.g., `=SMILES2IMG(A2, "preset=acs label=stereo rot=90")`). Bare flags or unknown options return `#VALUE!`.
* **Dedicated `[highlight]` (Arg 3):** Pass a SMARTS/SMILES query, exact 1-based atom selector (`@1-6,12`), or cell reference directly—no `"hl:" &` needed: `=SMILES2IMG(A2, , $B$3)`, `=SMILES2IMG(A2, "theme=bw", "c1ccccc1 C(=O)O")`, or `=SMILES2IMG(A2, , "@5-10")`.
* **Why Name/CAS & InChI Bridge via `NAME2SMILES` / `INCHI2SMILES`:** Name/CAS lookups depend on external PubChem salt/tautomer/isomer resolution, and Standard IUPAC InChI (`InChI=1S/...`) mobile-H normalization can reconstruct secondary amides as imidic acid tautomers. Bridging both through `=NAME2SMILES(A2)` and `=INCHI2SMILES(A2)` keeps the resolved SMILES explicit and inspectable across rendering, descriptors, and SMARTS matching, while `=INCHI2INCHIKEY(A2)` computes the 27-character key directly without loss.
* **Rich Multi-Step Reaction Diagrams:** Excel formulas strictly validate SMILES inputs; for multi-step diagrams with text annotations, custom arrow styles, or free 2D canvas layouts, use **Insert / Edit Float** (Freeform 2D KET) or **Word** / **PowerPoint**.
:::

## 2. Formula, MW, Exact Mass, Name (`4`)

All mass/formula calculations run **100% locally offline** via native RDKit `2026.09.3`. `=SMILES2NAME` resolves the built-in 115-compound catalog and 30-day local cache offline, and queries PubChem only when **`[SMILES]` ➔ `[Online Lookup]`** is **`ON`** ([Formula, MW, Exact Mass](/excel/properties)):

| Output | SMILES Formula | Type | Aspirin (`A2`) |
| :--- | :--- | :---: | :--- |
| **Substance Name** | `=SMILES2NAME(A2)` | `String` | `"Aspirin"` |
| **Chemical Formula (Hill)** | `=SMILES2FORMULA(A2)` | `String` | `"C9H8O4"` |
| **Molecular Weight (MW)** | `=SMILES2MW(A2)` | `Double` | `180.16` |
| **Monoisotopic Exact Mass** | `=SMILES2EXACTMASS(A2)` | `Double` | `180.0423` |

## 3. LogP, TPSA & 3D Structural Complexity (`6`)

All six medicinal chemistry and 3D descriptors execute offline in native RDKit `2026.09.3` ([LogP, TPSA & 3D](/excel/lipinski-adme)):

| Descriptor | SMILES Formula | Type | Aspirin |
| :--- | :--- | :---: | :--- |
| **LogP (Crippen)** | `=SMILES2LOGP(A2)` | `Double` | `1.31` |
| **TPSA (Å²)** | `=SMILES2TPSA(A2, [include_sp])` | `Double` | `63.60` |
| **Heavy Atoms** | `=SMILES2HEAVY(A2)` | `Integer` | `13` |
| **Total Rings (SymmSSSR)** | `=SMILES2RINGS(A2)` | `Integer` | `1` |
| **Aromatic Rings** | `=SMILES2AROMATIC(A2)` | `Integer` | `1` |
| **Fraction Csp³ (Fsp³)** | `=SMILES2FSP3(A2)` | `Double` | `0.11` |

## 4. Substructure Search (`1`)

Stereochemistry-aware (*R/S* & *E/Z*) Daylight SMARTS and SMILES substructure queries ([Substructure Search](/excel/sar)):

| Output | Formula | Type | Result |
| :--- | :--- | :---: | :--- |
| **Substructure Match** | `=SMILES.MATCH(target, "query")` | `Boolean` | `TRUE` / `FALSE` |

## 5. Identifier Conversions & Bridges (`9`)

Standardize Chemical Name, CAS Registry Number, Canonical SMILES, IUPAC InChI, and 27-character InChIKey ([Identifier Conversion](/excel/data-sdf)):

| Conversion | Formula | Type | Example Output |
| :--- | :--- | :---: | :--- |
| **Name or CAS # ➔ SMILES** | `=NAME2SMILES("Aspirin")` | `String` | `"CC(=O)Oc1ccccc1C(=O)O"` |
| **Strict CAS # ➔ SMILES** | `=CAS2SMILES("50-78-2")` | `String` | `"CC(=O)Oc1ccccc1C(=O)O"` |
| **Strict SMILES ➔ CAS #** | `=SMILES2CAS(A2)` | `String` | `"50-78-2"` |
| **Strict CAS # ➔ Name** | `=CAS2NAME("50-78-2")` | `String` | `"Aspirin"` |
| **Name / Alias ➔ CAS #** | `=NAME2CAS("Aspirin")` | `String` | `"50-78-2"` |
| **InChI ➔ Canonical SMILES** | `=INCHI2SMILES(A2)` | `String` | `"CC(=O)Oc1ccccc1C(=O)O"` |
| **SMILES ➔ Standard InChI** | `=SMILES2INCHI(A2)` | `String` | `"InChI=1S/C9H8O4/..."` |
| **SMILES ➔ InChIKey** | `=SMILES2INCHIKEY(A2)` | `String` | `"BSYNRYMUTXBXSQ-UHFFFAOYSA-N"` |
| **InChI ➔ InChIKey (Direct)** | `=INCHI2INCHIKEY(A2)` | `String` | `"BSYNRYMUTXBXSQ-UHFFFAOYSA-N"` |

## 6. Shared `[style]` (13 Canonical Keys) & `[highlight]` Spec

Both `=SMILES2IMG` and `=SMILES2IMG.FLOAT` share these exact space-separated `key=value` options in Arg 2 (`[style]`) and SMARTS query in Arg 3 (`[highlight]`) ([Styles & Highlights](/excel/styles-reactions)) — or click **`[SMILES]` ➔ `[Style Presets]`** (right-click ➔ **`Edit Style...`**) to edit them visually with live preview:

<FeatureMedia id="excel-style-matrix" />

| Key / Arg | Accepted Values | Default | Effect |
| :--- | :--- | :--- | :--- |
| **`preset=`** | `default` \| `acs` \| `acs-color` \| `wiley` \| `patent` \| `textbook` \| `expanded` \| `slide` \| `dark` \| `dark-mono` | `default` | 1st-class publication/education/slide bundle (`acs`: B&W 1.0/18%; `acs-color`: Color 1.0/18%; `wiley`: B&W 1.25/18%; `patent`: B&W 1.8/20%/CH₃; `textbook`: Color 1.5/all-C; `expanded`: B&W 1.4/all-C+H; `slide`: Color 2.0; `dark`: Pastel CPK 2.0; `dark-mono`: Pure White 2.0); individual keys override via CSS last-wins |
| **`theme=`** | `color` \| `bw` \| `dark` \| `dark-mono` | `color` | IUPAC CPK color, B&W monochrome, Dark Pastel CPK (white carbon), or Dark Pure White monochrome |
| **`bg=`** | `trans` \| CSS color \| `#RGB` / `#RRGGBB` | `trans` | Transparent canvas or solid background fill (`bg=white`, `bg=#1E293B`) |
| **`ink=`** | CSS color \| `#RGB` / `#RRGGBB` | *(by theme)* | Custom bond/carbon ink color (`ink=#1E40AF`, `ink=white`) |
| **`hl-color=`** | CSS color \| `#RGB` / `#RRGGBB` | Indigo red | Custom highlight color for `[highlight]` matches (`hl-color=#2563EB`) |
| **`weight=`** | `thin` (`1.0`) \| `normal` (`1.5`) \| `bold` (`2.0`) \| `0.5`..`3.0` | `normal` (`1.5`) | Bond stroke thickness multiplier |
| **`size=`** | `compact` (`48`) \| `normal` (`80`) \| `hd` (`120`) \| `30`..`200` | `normal` (`80`) | Output bond length in pixels |
| **`spacing=`** | `10`..`35` (%) | `18` | Double/triple bond separation percentage (`render-bond-spacing`) |
| **`margin=`** | `0`..`80` (px) | `30` | Outer canvas padding in pixels (`render-margins`) |
| **`carbon=`** | `skeletal` \| `methyl` \| `all` | *(auto)* | Carbon visibility: skeletal vertices, terminal `CH3`, or all `C` labels *(when omitted, ≤4 heavy atoms auto-show terminal `CH3`)* |
| **`label=`** | `none` or comma-list of `num`, `stereo`, `h`, `abs` | *(none)* | Atom numbers, true CIP *(R)/(S)* & *(E)/(Z)*, explicit `-H`, enhanced stereo (`abs`/`&1`/`or1`); repeated `label=` merges as union |
| **`rot=`** | Angle `-3600`..`3600` (e.g. `90`, `-45`) | `0` | Rigid planar clockwise rotation (preserves *R/S* stereochemistry) |
| **`align=`** | SMILES / SMARTS scaffold | *(none)* | Rigid-body 2D scaffold alignment across SAR series (case-sensitive; preserves *R/S*) |
| **Arg 3 `[highlight]`** | Space-separated SMARTS / `@1-6,12` / cell ref | *(none)* | Highlights matching SMARTS substructures and/or exact 1-based `@` atoms (`=SMILES2IMG(A2, , $B$3)`, `"@5-10"`) |

## 7. Status & Error Code Quick Reference

| Code | Meaning | Resolution |
| :---: | :--- | :--- |
| **`#N/A`** | `Online Lookup` is `OFF` (default) for an unlisted name/CAS, compound not found on PubChem (`SMILES2NAME`, `NAME2SMILES`, `CAS2*`, `*2CAS`), transition-metal/organometallic `LogP`/`TPSA` guardrail, or uncomputable property/conversion. | For unlisted names/CAS, click **`[SMILES]` ➔ `[Online Lookup]`** (`ON`) to auto-recalculate `#N/A` cells; otherwise check spelling or input type (e.g., reaction, R-group `*`, or transition-metal complex on Crippen `LogP`/Ertl `TPSA`). *(`=SMILES2IMG` stays briefly blank while queued rendering completes.)* |
| **`#VALUE!`** | Syntax error, invalid `[style]` / `[highlight]` / `align=` syntax, invalid CAS format or check digit on `CAS2SMILES`/`CAS2NAME`, non-SMILES passed to `SMILES2*`/`SMILES.MATCH`, non-InChI passed to `INCHI2SMILES`/`INCHI2INCHIKEY`, non-boolean `include_sp` on `SMILES2TPSA`, or empty cell. | Use space-separated `key=value` options in `[style]`, bridge Name/CAS/InChI via `=NAME2SMILES(A2)` / `=CAS2SMILES(A2)` / `=INCHI2SMILES(A2)` before passing to `=SMILES2*`, or open **`[SMILES]` ➔ `[Diagnostics]` ➔ `Show Diagnostics Log`** to inspect the exact message. |
