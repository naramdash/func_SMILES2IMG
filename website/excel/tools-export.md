# Style Presets, 12-Column TSV, 3D (`Mol*`)

Losslessly restyle formula-backed chemical tables across an entire Excel worksheet or selection with Style Presets, expand a molecule cell into a 12-column TSV descriptor row, and place interactive 3D protein models (`Mol*`) from PDB codes in cells.

## 1. Live Style Editor & Lossless Formula-Rewriting `Style Presets ∨`

Click the top of **`[SMILES]` ➔ `[Style Presets ∨]`** (or right-click ➔ **`Chemical Structure ➔ Edit Style...`**) to open the **Live-Preview Style Editor** for all 13 `[style]` keys and `[highlight]`, or click the **`∨`** dropdown arrow to apply 9 instant presets across your selection or entire worksheet:

<FeatureMedia id="excel-ribbon-tools" />

* **Lossless Formula Rewriting:** Quick presets rewrite standalone `=SMILES2IMG` (and `=SMILES2IMG.FLOAT`) formulas—including composed Name/CAS/InChI bridge calls like `=SMILES2IMG(NAME2SMILES(A2))`, `=SMILES2IMG(CAS2SMILES(A2))`, and `=SMILES2IMG(INCHI2SMILES(A2))`—by keeping the first argument intact, replacing only preset-owned visual tokens (`preset=`, `theme=`, `bg=`, `ink=`, `weight=`, `spacing=`, `carbon=`), and **preserving per-cell structural tokens (`label=`, `size=`, `margin=`, `rot=`, `align=`, `hl-color=`) as well as the 3rd `[highlight]` argument**. Applying `Standard Color` omits the default style argument cleanly (`=SMILES2IMG(A2)` or `=SMILES2IMG(A2, , $B$3)`).
* **Live-Preview Style Editor (`Customize Style...`):** Visually tune a 3×3 grid of 9 presets (`Standard`, `ACS 1996`, `ACS Color`, `Patent`, `Textbook`, `Exam / Full H`, `Slide Bold`, `Dark Pastel`, `Dark White`; `preset=wiley` also stays fully compatible in formulas), custom colors, weight/spacing/size/margin/rotation, CIP stereo, and dual-mode highlighting (**`Exact Atoms (@)`** for pinpoint click/bond/ring/drag selection + **`Pattern (SMARTS)`** & `Motifs ▾` for sheet-wide matching) with two-way `key=value` editing and a **`Keep per-item rot / align / highlight`** safeguard for multi-cell batch updates.
* **Dynamic Expression Compatibility & Composite Protection:** Formulas with dynamic expressions like `=SMILES2IMG(C5, $D$1, $B$3)` keep both `$D$1` and `$B$3` live without nesting bloat across repeated Style Presets runs, while composite wrapper formulas (such as `=IF(..., SMILES2IMG(...))`) are safely skipped without corruption.
* **Scope:** Select a multi-cell range to restyle only that selection, select a single cell to scan all formula cells on the **entire active worksheet**, or click an inserted 2D shape to restyle only that shape (with `STYLE:`/`HL:` persisted on shapes).

| `Style Presets ∨` Item | Formula Written in Excel | Typical Spreadsheet Use Case |
| :--- | :--- | :--- |
| **`Standard Color`** | `=SMILES2IMG(A2)` *(or `=SMILES2IMG(A2, , $B$3)`)* | Default IUPAC element colors over clean worksheet cells |
| **`ACS Journal (1996 B&W)`** | `=SMILES2IMG(A2, "preset=acs")` | ACS/RSC/Nature journal tables and clean monochrome printouts |
| **`ACS Journal (1996 Color)`** | `=SMILES2IMG(A2, "preset=acs-color")` | Color journal figures, TOCs, theses & grant tables with ACS thin geometry |
| **`Patent (Bold B&W)`** | `=SMILES2IMG(A2, "preset=patent")` | Bold USPTO/EPO/KIPO patent filings with terminal `CH3` labels |
| **`Textbook (All-C Color)`** | `=SMILES2IMG(A2, "preset=textbook")` | Classroom & general chemistry tables showing all `CH3`/`CH2`/`CH` carbon labels in CPK color |
| **`Exam / Expanded (Full H B&W)`** | `=SMILES2IMG(A2, "preset=expanded")` | High-school exam & worksheet tables with photocopy-crisp B&W all-C & explicit `-H` bonds |
| **`Presentation (Bold Color)`** | `=SMILES2IMG(A2, "preset=slide")` | Bold CPK strokes for bright lecture slides and conference posters |
| **`Dark Slide (Pastel Color)`** | `=SMILES2IMG(A2, "preset=dark")` | High-contrast pastel CPK + white carbon bonds over dark cells |
| **`Dark Slide (Pure White)`** | `=SMILES2IMG(A2, "preset=dark-mono")` | Crisp pure white monochrome over dark dashboards & projectors |
| **`Customize Style... (Preview)`** | Any minimal 13-key `[style]` + `[highlight]` | Interactive live-preview tuning (`preset=wiley`, `bg=white`, `ink=`, `label=`, `rot=`, `align=`) |

## 2. 12-Column TSV Row Expansion & WYSIWYG Identifier / SVG Export

Select any formula structure cell (`=SMILES2IMG`, including `=SMILES2IMG(NAME2SMILES(A2))`, `=SMILES2IMG(CAS2SMILES(A2))`, and `=SMILES2IMG(INCHI2SMILES(A2))`) or inserted picture shape and use **`[SMILES]`** (or right-click ➔ **`Chemical Structure`**) to pull underlying data back into Excel columns or graphics tools:

<FeatureMedia id="common-molecule-info" />

* **`Copy as Excel Row (TSV Columns)` (`Molecule Info`):** Pastes all **12 calculated descriptors** (`Name`, `Formula`, `MW`, `Exact Mass`, `LogP`, `TPSA`, `Heavy Atoms`, `Rings`, `Aromatic Rings`, `Fsp3`, `Canonical SMILES`, `InChIKey`) across adjacent columns in a single <kbd>Ctrl</kbd> + <kbd>V</kbd>—ideal when you want static values without writing 12 separate UDF columns ([full 5-format specification →](/editor/publishing)).
* **`Copy SMILES ∨` (`Copy SMILES`, `Copy InChI`, `Copy InChIKey`):** Primary click copies the resolved canonical SMILES (even from `=SMILES2IMG(NAME2SMILES("Aspirin"))`, `=SMILES2IMG(INCHI2SMILES(A2))`, CAS lookup cells, or legacy `.FLOAT` shapes); click the **`∨`** dropdown for **`Copy InChI`** or **`Copy InChIKey`**.
* **`Copy SVG ∨` (`Copy SVG`, `Copy CDXML`, `Copy KET`):** Primary click copies **WYSIWYG vector graphics** (`image/svg+xml` and raw `<svg>` XML text) honoring your cell's active `[style]` and `[highlight]` (even dynamic references like `$D$1` or `$B$3`) for Adobe Illustrator or Inkscape; click the **`∨`** dropdown for **`Copy CDXML (ChemDraw)`** (writes native binary CDX + CDXML + plain `<CDXML>` text simultaneously so you can press <kbd>Ctrl</kbd> + <kbd>V</kbd> directly in ChemDraw Desktop) or **`Copy KET (Ketcher)`**.

## 3. Cell-Driven 3D Proteins via `Mol*`

Embed 360°-rotatable 3D macromolecular models (`.glb`) or transparent 2D protein figures (`.png`) directly over an Excel sheet using the built-in **Mol\*** viewer:

<FeatureMedia id="common-molstar-3d" />

1. **Local Files Offline or Auto-Detect PDB ID Online:** With the default **`[Online Lookup: OFF]`**, Mol\* opens offline without automatic remote downloads so you can open local `.pdb` / `.cif` / `.sdf` files safely. Turn **`[SMILES]` ➔ `[Online Lookup]`** **`ON`** to fetch public entries directly—if your selected cell already contains a 4-character PDB code (`1CRN`, `4HHB`, `6LU7`, `1BNA`), Mol\* loads that entry immediately.
2. **Choose Mode & Representation:** Configure **Cartoon**, **Surface**, or **Ball & Stick** views and select **`3D Model (GLB)`** for live rotation on the worksheet or **`2D Picture`** for a lightweight transparent PNG.
3. **Edit Later at the Same Angle:** Press <kbd>Ctrl</kbd> + <kbd>Enter</kbd> (**`Apply to Worksheet`**). **Double-click** the placed protein object anytime to reopen Mol\* with your saved representation and camera viewpoint.

## Related Guides

- [**Ribbon & Context Menus**](/excel/ribbon) — Complete Excel `[SMILES]` ribbon map, 3 cell/picture context menus, and the Indigo parser log
- [**Mol\* 3D Viewer Manual**](/editor/molstar) — Protein representations, ligand binding sites, and offline local PDB/CIF loading
