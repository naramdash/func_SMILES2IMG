# Reaction SMILES (`>>` & `>reagent>`)

Render organic synthesis reactions directly inside Excel cells with **`=SMILES2IMG`** (and **`=SMILES2IMG.FLOAT`** on Excel 2016–2021) using standard Daylight reaction SMILES (`reactants>>products` or `reactants>reagents>products`), with offline **Ketcher 2D** editing and full styling support.

<FormulaTable
  title="Reaction SMILES Sheet"
  :columns='["Reaction SMILES", "Formula"]'
  :rows='[
    { input: "O=C(O)c1ccccc1O.CC(=O)OC(=O)C>>CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2IMG(A2)", desc: "Aspirin acetylation reaction (>>) in standard IUPAC color", out: "Color reaction" },
    { input: "CC(=O)O.OCC>[H+]>CC(=O)OCC.O", formula: "=SMILES2IMG(A3, \"theme=bw\")", desc: "Monochrome ACS reaction with reagent above arrow", out: "B&W reaction" }
  ]'
/>

<FeatureMedia id="excel-reactions-ket" />

## 1. Drawing & Editing Reaction SMILES in Excel

1. Select a target cell and click **`[SMILES]` ➔ `[Insert / Edit In-cell]`** on the Excel ribbon (or type a reaction SMILES such as `CC(=O)O.OCC>[H+]>CC(=O)OCC.O` into `A2` and enter `=SMILES2IMG(A2)` in `B2`).
2. Inside the offline **Ketcher 2D** editor, draw reactants, `+`, a single reaction arrow (`➔`), and products.
3. Press <kbd>Ctrl</kbd> + <kbd>Enter</kbd> to save the clean reaction SMILES as `=SMILES2IMG("...")` (or `=SMILES2IMG.FLOAT("...")` on Excel 2016–2021).
4. **Double-click** that cell anytime to reopen Ketcher and edit reactants or products in place.

::: tip Cell Formulas (`=SMILES2IMG`) vs. Freeform 2D Picture (KET)
Excel cell formulas strictly accept **SMILES-convertible structures** (single molecules and simple single-arrow `>>` reactions) so tables stay lightweight and sortable.

Need **multi-step reaction cascades, catalyst/temperature text annotations, R-group scaffolds (`R1`/`R2`), polymer brackets, or custom 2D layouts** right on your Excel sheet?
* **Direct Entry:** Click **`[SMILES]` ➔ `[Insert / Edit Float]`** (or right-click any cell ➔ **`Chemical Structure` ➔ `Insert / Edit Float...`**) to place a standalone `xlFreeFloating` KET diagram that never stretches when table columns resize (or edit a selected floating 2D picture in place).
* **Automatic Rescue Fallback:** If you start in normal cell mode (`Insert / Edit In-cell`) or `Paste Structure` with non-SMILES elements, `func_SMILES2IMG` asks whether to insert the diagram as a **Freeform 2D Picture (KET)** (leaving existing cell formulas untouched) or return to Ketcher without losing your drawing.
* Full round-trip **double-click editing**, **`Copy SMILES / SVG / CDXML / KET`**, **`Molecule Info`**, and **`Style Editor / Style Presets`** work identically on Freeform 2D Pictures—just like in [**Microsoft Word**](/word/structures) and [**PowerPoint**](/powerpoint/slides-structures).
:::

## 2. Applying Shared `[style]` & `[highlight]` Options to Reaction SMILES

`=SMILES2IMG` and `=SMILES2IMG.FLOAT` apply all `key=value` styling tokens and `[highlight]` SMARTS across every reactant, arrow, reagent, and product simultaneously:

| Use Case | Excel Formula | Result |
| :--- | :--- | :--- |
| **Standard IUPAC Color (Transparent)** | `=SMILES2IMG(A2)` | Colored heteroatoms (`O` red, `N` blue) with transparent background |
| **ACS Journal Monochrome B&W** | `=SMILES2IMG(A2, "theme=bw")` | High-contrast black-and-white publication reaction scheme |
| **Substructure Highlighting** | `=SMILES2IMG(A2, , "c1ccccc1")` | Highlights matching scaffolds across reactants and products |
| **Dark Slide / Dashboard White Ink** | `=SMILES2IMG(A2, "theme=dark bg=#0F172A")` | Crisp white arrows and bonds + heteroatoms over dark backgrounds |
| **Legacy Excel (2016–2021)** | `=SMILES2IMG.FLOAT(A2, "theme=bw")` | Cell-anchored floating reaction image (`xlMoveAndSize`) |

## 3. Exporting Reactions to SVG, ChemDraw (CDXML) & Ketcher (KET)

Select a rendered reaction cell and open the **SMILES** tab.

* **Copy PNG** copies a transparent image. Its arrow offers **Copy Vector SVG** for Illustrator, Inkscape, or PowerPoint.
* **`Copy SMILES ∨` ➔ `Copy CDXML (ChemDraw)`**: Exports the reaction to ChemDraw XML (`<CDXML>`) for ChemDraw editing or pasting back via **`Paste Structure`**.
* **`Copy SMILES ∨` ➔ `Copy KET (Ketcher)`**: Copies Ketcher JSON so you can paste the reaction directly into Word, PowerPoint, or Ketcher web.

## Related Guides

- [**Styles & Highlights**](/excel/styles-reactions) — Complete list of the 13 canonical `[style]` keys and `[highlight]` across both `SMILES2IMG` and `SMILES2IMG.FLOAT`
- [**SMILES, InChI**](/excel/structures) — Multi-row SMILES/InChI tables and strict notation isolation
- [**Ketcher 2D Sketcher Manual**](/editor/) — Toolbar shortcuts for reaction arrows, atom-mapping, and stereocenters
