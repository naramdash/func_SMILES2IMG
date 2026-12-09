# Styles & Substructure Highlights

All 6 structure image functions (**`=SMILES2IMG`**, **`=NAME2IMG`**, **`=INCHI2IMG`**, and their `.FLOAT` equivalents) use the exact same 2nd (`[background]`), 3rd (`[style]`), and 4th (`[transform]`) arguments—so one style vocabulary controls monochrome journals, dark mode, highlights, and labels across every formula.

<FormulaTable
  title="Styling & Highlighting Sheet"
  :columns='["SMILES", "Formula"]'
  :rows='[
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2IMG(A2, \"\", \"bw\")", desc: "ACS monochrome black-and-white line art", out: "B&W image" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2IMG(A3, \"#1E293B\", \"white\")", desc: "Dark slate cell background with white bonds", out: "Dark Mode" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2IMG(A4, \"\", \"hl:c1ccccc1\")", desc: "Color highlight on benzene substructure atoms", out: "Highlighted" }
  ]'
/>

## 1. Shared 4-Argument Anatomy

| Argument | Position | Default | Supported Values |
| :--- | :---: | :--- | :--- |
| `input` | 1st | *(Required)* | SMILES (or Reaction SMILES `>>`), Name/CAS, or InChI cell/string |
| `[background]` | 2nd | `""` (`trans`) | `""` / `"trans"`, `"white"`, CSS color (`"yellow"`), or `#RRGGBB` hex fill |
| `[style]` | 3rd | `""` (`color`) | `"color"`, `"bw"`, `"white"`, `"ink=#HEX"`, `"hl:<smarts>"`, `"hl(#HEX):<smarts>"`, `"align:<smarts>"`, `"thin"`, `"bold"`, `"hd"`, `"compact"`, `"num"`, `"stereo"`, `"h"`, `"all-c"` |
| `[transform]` | 4th | `""` | `"rot90"`, `"rot180"`, `"rot270"`, arbitrary `"rot<deg>"` (e.g. `"rot30"`, `"rot-45"`), `"align:<smarts>"` *(also accepted inside `[style]`)* |

::: tip Shortcut for Monochrome (`"bw"`)
Pass `"bw"` (or `FALSE`) directly in the 2nd argument to skip empty quotes: `=SMILES2IMG(A2, "bw")` and `=NAME2IMG("Aspirin", "bw")`.
:::

## 2. Copy-Ready Style, Highlight & Transform Matrix

<FeatureMedia id="excel-style-matrix" />

| Target Look | Formula Example | Visual Effect |
| :--- | :--- | :--- |
| **Standard IUPAC Color** | `=SMILES2IMG(A2)` | Colored heteroatoms (`O` red, `N` blue) over transparent cells |
| **ACS Journal Monochrome** | `=SMILES2IMG(A2, "", "bw")` | Publication black-and-white line art (`mono`, `black`, `grayscale`) |
| **Opaque White Card Box** | `=SMILES2IMG(A2, "white", "bw")` | Solid white fill—blocks shaded cell backgrounds behind the drawing |
| **Dark Mode (White Ink)** | `=SMILES2IMG(A2, "#1E293B", "white")` | Crisp white bonds over dark navy/slate dashboard cells |
| **Custom Brand Ink Color** | `=SMILES2IMG(A2, "", "ink=#1E40AF")` | Custom hex/CSS bond color (`line=#HEX`, `base=#HEX`) |
| **Substructure Highlight** | `=SMILES2IMG(A2, "", "hl:c1ccccc1")` | Colors matching SMILES/SMARTS substructure atoms and bonds |
| **Multi-Query & Custom Color Highlight** | `=SMILES2IMG(A2, "", "hl(#2563EB):c1ccccc1 hl:C(=O)O")` | Highlights the union of multiple SMARTS queries with a custom hex/CSS highlight color (`hl-color=#HEX`) |
| **SAR Scaffold Alignment** | `=SMILES2IMG(A2, "", "align:c1ccccc1C(=O)O")` | Rigid-body 2D orientation lock onto a common core across SAR rows (preserves *R/S* stereochemistry) |
| **Dynamic Header Highlight** | `=SMILES2IMG(A6, "", "hl:"&$B$3)` | Edit query cell `$B$3` once to re-highlight an entire screening table |
| **Line Weight & HD Resolution** | `=SMILES2IMG(A2, "", "bold hd")` | Adjusts bond stroke (`thin` / `bold`) and pixel resolution (`hd`/`dpi=300` or `compact`) |
| **NMR Atom Numbers & Stereo** | `=SMILES2IMG(A2, "", "num stereo")` | 1-based atom indices (`1, 2, 3...`) and CIP *R/S*, *E/Z* descriptors |
| **Explicit H & Carbon Vertices** | `=SMILES2IMG(A2, "", "h all-c")` | Unfolds explicit `-H` atoms and draws `C` symbols on carbons |
| **2D Planar Rotation** | `=SMILES2IMG(A2, "", "rot90")` / `"rot30"` | Clockwise `90°`/`180°`/`270°` or arbitrary `rot<deg>` planar rotation (preserves chiral R/S configuration) |

## 3. Combine Tokens & Lossless Batch Restyling

* **Flexible Delimiters:** Separate multiple `[style]` tokens using spaces (`"bw num"`), commas (`"bw, num"`), pipes (`"bw|num"`), semicolons (`"bw;num"`), or `+` (`"bw+num"`).
* **Background & Ink Aliases:** Transparent backgrounds accept `""`, `"trans"`, `"transparent"`, `"none"`, `"clear"`, and `"nobg"` (or `"bg=#HEX"` for solid fills); custom ink accepts `"ink=#HEX"`, `"line=#HEX"`, and `"base=#HEX"`.
* **Pure EPAM Indigo Labeling:** Without explicit `"h"` or `"all-c"`, rendering delegates cleanly to EPAM Indigo's `terminal-hetero` mode (for molecules with ≤4 heavy atoms) and `hetero` mode (larger molecules), with no heuristic pseudo-methyl/chiral-H overrides.
* **Stereochemistry Preservation (`flip` Ignored):** Planar rotations (`rot90`, `rot180`, `rot270`, and arbitrary `rot<deg>`) and rigid-body `align:<smarts>` preserve absolute 2D stereochemistry; legacy horizontal/vertical reflection tokens (`flip`, `flipx`, `flipy`) are silently ignored so R/S configurations cannot be accidentally inverted.
* **Lossless Sheet Conversion:** Restyle hundreds of existing structure formulas at once with **`[SMILES]` ➔ `[Batch Style]`**—preserving existing `hl:`, `align:`, `thin`/`bold`/`hd`, `num`, `stereo`, `h`, `all-c`, and rotation options ([Batch Style, TSV, 3D](/excel/tools-export)).

## Related Guides

- [**All 33 Functions**](/excel/formulas) — Full parameter catalog and accepted style aliases
- [**Substructure Search**](/excel/sar) — Pair `hl:<SMARTS>` with `=SMILES.MATCH` and the 12-group SMARTS dictionary
- [**Batch Style, TSV, 3D**](/excel/tools-export) — Convert an entire sheet cleanly to ACS B&W or Dark Mode
