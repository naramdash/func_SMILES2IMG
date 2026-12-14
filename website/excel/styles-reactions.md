# Styles & Substructure Highlights

Both structure image functions (**`=SMILES2IMG`** and **`=SMILES2IMG.FLOAT`**) share the exact same **3-argument signature** `(smiles, [style], [highlight])`—using a single, space-separated `key=value` style vocabulary and a dedicated 3rd argument for SMARTS substructure highlighting.

<FormulaTable
  title="Styling & Highlighting Sheet"
  :columns='["SMILES", "Formula"]'
  :rows='[
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2IMG(A2, \"preset=acs\")", desc: "ACS Document 1996 monochrome line art (thin 1.0, 18% spacing)", out: "ACS B&W" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2IMG(A3, \"preset=dark bg=#1E293B\")", desc: "Dark slate cell background with pastel CPK + white carbon bonds", out: "Dark Pastel" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2IMG(A4, , \"c1ccccc1\")", desc: "Color highlight on benzene substructure atoms (3rd arg)", out: "Highlighted" }
  ]'
/>

## 1. Shared 3-Argument Anatomy

| Argument | Position | Default | Supported Values |
| :--- | :---: | :--- | :--- |
| `smiles` | 1st | *(Required)* | Strict SMILES (or Reaction SMILES `>>`), or nested `NAME2SMILES(...)` / `CAS2SMILES(...)` / `INCHI2SMILES(...)` bridge expression |
| `[style]` | 2nd | `""` | Space-separated `key=value` options using the **13 canonical keys** (`preset=`, `theme=`, `bg=`, `ink=`, `hl-color=`, `weight=`, `size=`, `spacing=`, `margin=`, `carbon=`, `label=`, `rot=`, `align=`) |
| `[highlight]` | 3rd | `""` | SMARTS/SMILES substructure query, exact 1-based atom selector (`@1-6,12`, matching `label=num`), or cell reference (e.g., `$B$3`); space-separated for multiple union queries (`"c1ccccc1 @13-15"`) |

::: tip Pure `key=value` + Space-Only Rules (Strict `#VALUE!` Guard)
* Every `[style]` token must be **`key=value`** separated by **spaces only** (no bare flags like `"bw"`, no `,`/`|`/`;`/`+` token separators, and no legacy booleans/numbers).
* Unrecognized keys, invalid color/angle/preset values, or invalid SMARTS in `[highlight]` / `align=` return **`#VALUE!`** immediately and write the exact reason to **`[SMILES]` ➔ `[Diagnostics]`**.
* **`preset=` composes cleanly with CSS last-wins overrides:** `"preset=acs weight=1.5 label=stereo"` applies ACS 1996 defaults first, then overrides bond weight to `1.5` and adds CIP stereolabels. Duplicate keys follow **last-wins** semantics, except **`label=`** which merges as a **union** (`"label=num label=stereo"` equals `"label=num,stereo"`; use `label=none` to reset).
* **Prefer clicking instead of typing?** Select any formula cell and click **`[SMILES]` ➔ `[Style Presets]`** (or right-click ➔ **`Edit Style...`**) to edit `[style]` and `[highlight]` visually with live preview!
:::

## 2. Copy-Ready Style, Highlight & Transform Matrix

<FeatureMedia id="excel-style-matrix" />

| Target Look | Formula Example | Visual Effect |
| :--- | :--- | :--- |
| **Standard IUPAC Color** | `=SMILES2IMG(A2)` | Colored heteroatoms (`O` red, `N` blue) over transparent cells (`theme=color bg=trans`) |
| **ACS 1996 Journal B&W** | `=SMILES2IMG(A2, "preset=acs")` | Publication monochrome line art (`theme=bw weight=1.0 spacing=18`) |
| **ACS 1996 Journal Color** | `=SMILES2IMG(A2, "preset=acs-color")` | ACS 1996 thin geometry (`weight=1.0 spacing=18`) with CPK heteroatom colors for color journals, TOCs & theses |
| **Wiley / Angewandte B&W** | `=SMILES2IMG(A2, "preset=wiley")` | Slightly bolder journal B&W (`theme=bw weight=1.25 spacing=18`) |
| **Patent Filing (Bold B&W)** | `=SMILES2IMG(A2, "preset=patent")` | Bold USPTO/EPO/KIPO monochrome (`theme=bw weight=1.8 spacing=20 carbon=methyl`) |
| **Textbook (All-C Color)** | `=SMILES2IMG(A2, "preset=textbook")` | Classroom & general chemistry CPK color with all carbons/CH₃/CH₂ shown (`carbon=all weight=1.5`) |
| **Exam / Expanded (Full H B&W)** | `=SMILES2IMG(A2, "preset=expanded")` | High-school exam & worksheet expanded B&W (`theme=bw weight=1.4 carbon=all` + explicit `-H` bonds) |
| **Presentation Bold Color** | `=SMILES2IMG(A2, "preset=slide")` | Bold CPK strokes (`weight=2.0`) for bright slides and posters |
| **Dark Slide (Pastel CPK)** | `=SMILES2IMG(A2, "preset=dark bg=#1E293B")` | High-contrast pastel heteroatoms + crisp white carbon bonds (`weight=2.0`) |
| **Dark Slide (Pure White)** | `=SMILES2IMG(A2, "preset=dark-mono bg=#0F172A")` | Pure white monochrome bold bonds for projectors & dark UIs |
| **Opaque White Card Box** | `=SMILES2IMG(A2, "bg=white")` | Solid white fill—blocks shaded cell backgrounds behind the drawing |
| **Custom Brand Ink Color** | `=SMILES2IMG(A2, "bg=aliceblue ink=#1E40AF")` | Custom `#RGB`/`#RRGGBB` or CSS named background & brand bond color |
| **Substructure Highlight** | `=SMILES2IMG(A2, , "c1ccccc1")` | Colors matching SMILES/SMARTS substructure atoms and bonds in default highlight red |
| **Exact Atom Selection (`@`)** | `=SMILES2IMG(A2, "label=num", "@1-6,13")` | Highlights **only** the exact 1-based atoms (matching `label=num`) and bonds between them—never catches symmetric or repeated groups elsewhere |
| **Multi-Query & Custom Color Highlight** | `=SMILES2IMG(A2, "preset=acs hl-color=#2563EB", "c1ccccc1 C(=O)O")` | Highlights the union of multiple space-separated SMARTS queries in a custom `#hex` or CSS color |
| **Dynamic Header Highlight** | `=SMILES2IMG(A6, , $B$3)` | Reference query cell `$B$3` directly—edit `$B$3` once to re-highlight an entire screening table *(blank cell renders cleanly with no highlight)* |
| **SAR Scaffold Alignment** | `=SMILES2IMG(A2, "align=c1ccccc1C(=O)O")` | Rigid-body 2D orientation lock onto a common core across SAR rows (preserves *R/S* stereochemistry) |
| **Weight, Spacing, Size & Margin** | `=SMILES2IMG(A2, "weight=1.8 spacing=22 size=hd margin=40")` | Fine numeric control: `weight=0.5..3.0` (`thin\|normal\|bold`), `spacing=10..35` (%), `size=30..200` (`compact\|normal\|hd`), `margin=0..80` (px) |
| **NMR Numbers & CIP Stereo** | `=SMILES2IMG(A2, "label=num,stereo")` | 1-based atom indices (`1, 2, 3...`) and true CIP *(R)/(S)* + *(E)/(Z)* descriptors *(add `abs` for enhanced stereo `abs`/`&1`/`or1`)* |
| **Carbon Style & Explicit H** | `=SMILES2IMG(A2, "carbon=methyl")` / `"carbon=all label=h"` | `carbon=skeletal\|methyl\|all` controls skeletal vertices, terminal `CH3`, or explicit `C`; `label=h` unfolds explicit `-H` atoms |
| **2D Planar Rotation** | `=SMILES2IMG(A2, "rot=90")` / `"rot=-45"` | Clockwise planar rotation (`-3600` to `3600` deg; preserves chiral *R/S* configuration) |

## 3. Canonical 13 Keys, Live Style Editor & Lossless Restyling

* **Exact Color Formats:** `bg=` accepts `trans`, strict CSS named colors (e.g., `white`, `aliceblue`, `black`), or `#RGB` / `#RRGGBB` with a leading `#`. `ink=` and `hl-color=` accept strict CSS named colors or `#RGB` / `#RRGGBB`.
* **Pure EPAM Indigo Labeling & CIP Stereo:** Without `carbon=` or `label=h`, rendering delegates cleanly to EPAM Indigo's `terminal-hetero` mode (≤4 heavy atoms) and `hetero` mode (larger molecules). Enabling `label=stereo` computes and draws real Cahn-Ingold-Prelog *(R)/(S)* tetrahedral and *(E)/(Z)* alkene stereodescriptors cleanly without overlapping bonds.
* **Stereochemistry Preservation:** Planar rotations (`rot=<deg>`) and rigid-body `align=<SMARTS>` preserve absolute 2D stereochemistry; mirror reflections are intentionally unsupported so *R/S* configurations cannot be accidentally inverted.
* **Visual Style Editor & Lossless Sheet Conversion (`Style Presets ∨`):** Click **`[SMILES]` ➔ `[Style Presets]`** (or right-click ➔ **`Edit Style...`**) to customize all 13 keys and `[highlight]` with a live preview, or pick one of 9 quick presets from **`Style Presets ∨`**—automatically rewriting visual/preset tokens (and omitting default `Standard Color` cleanly as `=SMILES2IMG(A2)` or `=SMILES2IMG(A2, , $B$3)`) while preserving per-cell `label=`, `rot=`, `align=`, `hl-color=`, and `[highlight]` ([Style Presets, TSV, 3D](/excel/tools-export)).

## Related Guides

- [**All 22 Functions**](/excel/formulas) — Full parameter catalog and the 13 canonical `[style]` keys
- [**Substructure Search**](/excel/sar) — Pair `[highlight]` with `=SMILES.MATCH` and the 12-group SMARTS dictionary
- [**Style Presets, TSV, 3D**](/excel/tools-export) — Live-preview Style Editor & 9 one-click presets across sheets
