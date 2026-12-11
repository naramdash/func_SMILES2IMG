# Styles & Substructure Highlights

All 6 structure image functions (**`=SMILES2IMG`**, **`=NAME2IMG`**, **`=INCHI2IMG`**, and their `.FLOAT` equivalents) share the exact same **3-argument signature** `(input, [style], [highlight])`—using a single, space-separated `key=value` style vocabulary and a dedicated 3rd argument for SMARTS substructure highlighting.

<FormulaTable
  title="Styling & Highlighting Sheet"
  :columns='["SMILES", "Formula"]'
  :rows='[
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2IMG(A2, \"theme=bw\")", desc: "ACS monochrome black-and-white line art", out: "B&W image" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2IMG(A3, \"theme=dark bg=#1E293B\")", desc: "Dark slate cell background with white bonds + heteroatoms", out: "Dark Mode" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2IMG(A4, , \"c1ccccc1\")", desc: "Color highlight on benzene substructure atoms (3rd arg)", out: "Highlighted" }
  ]'
/>

## 1. Shared 3-Argument Anatomy

| Argument | Position | Default | Supported Values |
| :--- | :---: | :--- | :--- |
| `input` | 1st | *(Required)* | Strict SMILES (or Reaction SMILES `>>`), Name/CAS, or strict InChI cell/string |
| `[style]` | 2nd | `""` | Space-separated `key=value` options using the **9 canonical keys** below (`theme=`, `bg=`, `ink=`, `hl-color=`, `label=`, `weight=`, `size=`, `rot=`, `align=`) |
| `[highlight]` | 3rd | `""` | SMARTS/SMILES substructure query or cell reference (e.g., `$B$3`); space-separated for multiple union queries (`"c1ccccc1 C(=O)[OH]"`) |

::: tip Pure `key=value` + Space-Only Rules (Strict `#VALUE!` Guard)
* Every `[style]` token must be **`key=value`** separated by **spaces only** (no bare flags like `"bw"`, no `,`/`|`/`;`/`+` token separators, and no legacy booleans/numbers).
* Unrecognized keys, invalid color/angle/preset values, or invalid SMARTS in `[highlight]` / `align=` return **`#VALUE!`** immediately and write the exact reason to **`[SMILES]` ➔ `[Diagnostics]`**.
* **`theme=` and `bg=` are orthogonal (order-independent):** `"theme=dark bg=#1E293B"` and `"bg=#1E293B theme=dark"` produce the exact same output. Duplicate keys follow CSS **last-wins** semantics, except **`label=`** which merges as a **union** (`"label=num label=stereo"` equals `"label=num,stereo"`).
:::

## 2. Copy-Ready Style, Highlight & Transform Matrix

<FeatureMedia id="excel-style-matrix" />

| Target Look | Formula Example | Visual Effect |
| :--- | :--- | :--- |
| **Standard IUPAC Color** | `=SMILES2IMG(A2)` | Colored heteroatoms (`O` red, `N` blue) over transparent cells (`theme=color bg=trans`) |
| **ACS Journal Monochrome** | `=SMILES2IMG(A2, "theme=bw")` | Publication black-and-white line art over transparent cells |
| **Opaque White Card Box** | `=SMILES2IMG(A2, "bg=white")` | Solid white fill—blocks shaded cell backgrounds behind the drawing |
| **White Card + ACS B&W** | `=SMILES2IMG(A2, "theme=bw bg=white")` | Monochrome journal art on an opaque white card |
| **Dark Mode (White Ink + IUPAC)** | `=SMILES2IMG(A2, "theme=dark bg=#1E293B")` | Crisp white carbon bonds + colored heteroatoms over dark cells *(use `"theme=bw ink=white"` for pure white monochrome)* |
| **Custom Brand Ink Color** | `=SMILES2IMG(A2, "ink=#1E40AF")` | Custom `#RGB`/`#RRGGBB` or CSS named bond color (`bg=aliceblue ink=#1E40AF`) |
| **Substructure Highlight** | `=SMILES2IMG(A2, , "c1ccccc1")` | Colors matching SMILES/SMARTS substructure atoms and bonds in default highlight red |
| **Multi-Query & Custom Color Highlight** | `=SMILES2IMG(A2, "theme=bw hl-color=#2563EB", "c1ccccc1 C(=O)O")` | Highlights the union of multiple space-separated SMARTS queries in a custom `#hex` or CSS color |
| **Dynamic Header Highlight** | `=SMILES2IMG(A6, , $B$3)` | Reference query cell `$B$3` directly—edit `$B$3` once to re-highlight an entire screening table *(blank cell renders cleanly with no highlight)* |
| **SAR Scaffold Alignment** | `=SMILES2IMG(A2, "align=c1ccccc1C(=O)O")` | Rigid-body 2D orientation lock onto a common core across SAR rows (preserves *R/S* stereochemistry) |
| **Line Weight & HD Resolution** | `=SMILES2IMG(A2, "weight=bold size=hd")` | Adjusts bond stroke (`weight=thin\|normal\|bold`) and scale (`size=compact\|normal\|hd`) |
| **NMR Atom Numbers & Stereo** | `=SMILES2IMG(A2, "label=num,stereo")` | 1-based atom indices (`1, 2, 3...`) and CIP *R/S*, *E/Z* descriptors |
| **Explicit H & Carbon Vertices** | `=SMILES2IMG(A2, "label=h,all-c")` | Unfolds explicit `-H` atoms and draws `C` symbols on carbons |
| **2D Planar Rotation** | `=SMILES2IMG(A2, "rot=90")` / `"rot=-45"` | Clockwise planar rotation (`-3600` to `3600` deg; preserves chiral *R/S* configuration) |

## 3. Canonical 9 Keys & Lossless Batch Restyling

* **Exact Color Formats:** `bg=` accepts `trans`, strict CSS named colors (e.g., `white`, `aliceblue`, `black`), or `#RGB` / `#RRGGBB` with a leading `#`. `ink=` and `hl-color=` accept strict CSS named colors or `#RGB` / `#RRGGBB`.
* **Pure EPAM Indigo Labeling:** Without `label=h` or `label=all-c`, rendering delegates cleanly to EPAM Indigo's `terminal-hetero` mode (for molecules with ≤4 heavy atoms) and `hetero` mode (larger molecules), with no heuristic pseudo-methyl/chiral-H overrides.
* **Stereochemistry Preservation:** Planar rotations (`rot=<deg>`) and rigid-body `align=<SMARTS>` preserve absolute 2D stereochemistry; mirror reflections are intentionally unsupported so *R/S* configurations cannot be accidentally inverted.
* **Lossless Sheet Conversion (`Batch Style`):** Restyle hundreds of existing structure formulas at once with **`[SMILES]` ➔ `[Batch Style]`**—automatically rewriting only `theme=`/`bg=`/`ink=` (and omitting default `Standard Color` cleanly as `=SMILES2IMG(A2)` or `=SMILES2IMG(A2, , $B$3)`) while preserving `label=`, `weight=`, `size=`, `rot=`, `align=`, `hl-color=`, and the 3rd `[highlight]` argument ([Batch Style, TSV, 3D](/excel/tools-export)).

## Related Guides

- [**All 33 Functions**](/excel/formulas) — Full parameter catalog and the 9 canonical `[style]` keys
- [**Substructure Search**](/excel/sar) — Pair `[highlight]` with `=SMILES.MATCH` and the 12-group SMARTS dictionary
- [**Batch Style, TSV, 3D**](/excel/tools-export) — Convert an entire sheet cleanly to ACS B&W or Dark Mode
