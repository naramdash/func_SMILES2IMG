# Reaction Schemes (`>>` SMILES & KET)

Render reaction SMILES (`>>`, `>reagent>`) directly with **`=SMILES2IMG`**, or embed multi-step organic synthesis pathways—including custom arrow layouts, `+` signs, catalysts, solvents, and stereochemical coordinates—via **`=KET2IMG`** with lossless round-trip editing in **Ketcher 2D**.

<FormulaTable
  title="Reaction Scheme (SMILES & KET) Sheet"
  :columns='["Reaction SMILES / KET", "Formula"]'
  :rows='[
    { input: "CC(=O)O.OCC>>CC(=O)OCC.O", formula: "=SMILES2IMG(A2)", desc: "Render reaction SMILES (>>) in standard IUPAC color", out: "Color reaction" },
    { input: "CC(=O)O.OCC>[H+]>CC(=O)OCC.O", formula: "=SMILES2IMG(A3, \"\", \"bw\")", desc: "Render monochrome ACS reaction with reagent above arrow", out: "B&W reaction" }
  ]'
/>

<FeatureMedia id="excel-reactions-ket" />

## 1. Direct Reaction SMILES (`>>`) vs. Lossless KET Canvases

* **Direct Reaction SMILES (`=SMILES2IMG` / `=SMILES2IMG.FLOAT`):** Pass standard reaction SMILES (`reactants>>products` or `reactants>reagents>products`, such as `CC(=O)O.OCC>[H+]>CC(=O)OCC.O`) straight into `=SMILES2IMG(A2)` with full `[bg]`, `[style]` (`"bw"`, `"white"`, `"hl:..."`), and offline Indigo layout support. Empty (`>>`) or invalid-valence reaction strings return `#VALUE!`.
* **Lossless Ketcher 2D Diagrams (`=KET2IMG` / `=KET2IMG.FLOAT`):** Use KET JSON whenever you need multi-step cascades, custom arrow angles, temperature/solvent text annotations, or exact atom coordinates:
  1. Select a blank target cell and click **`[SMILES]` ➔ `[Insert / Edit (KET)]`** on the Excel ribbon *(note: **`[Insert / Edit (SMILES)]`** also automatically saves as `=KET2IMG(...)` whenever reaction arrows or multiple components are drawn)*.
  2. Draw reactants, reaction arrows (`➔`), `+` symbols, catalysts/temperatures above/below the arrow, and products inside the offline **Ketcher 2D** editor.
  3. Press <kbd>Ctrl</kbd> + <kbd>Enter</kbd> to embed the scheme as `=KET2IMG("...")` (or `=KET2IMG.FLOAT("...")` on Excel 2016–2021).
  4. **Double-click** that cell anytime to reopen Ketcher—every arrow angle, reagent layout, stereocenter, and text annotation reloads intact for updating.

::: tip Auto-Detection with `=SMILES2IMG`
Even if a column mixes single-molecule SMILES strings, reaction SMILES (`>>`), IUPAC InChI strings, and Ketcher KET JSON strings, `=SMILES2IMG(A2)` automatically detects each format and renders it seamlessly.
:::

## 2. Applying Shared Styles (`[bg]`, `[style]`) to Reaction Schemes

Because `=KET2IMG` and `=KET2IMG.FLOAT` use the exact same styling parser as `=SMILES2IMG`, you can adapt an entire synthesis route for manuscripts or dark slides without redrawing it:

| Use Case | Excel Formula | Result |
| :--- | :--- | :--- |
| **Standard IUPAC Color (Transparent)** | `=KET2IMG(A2)` | Colored heteroatoms (`O` red, `N` blue) with transparent background |
| **ACS Journal Monochrome B&W** | `=KET2IMG(A2, "", "bw")` *(or `=KET2IMG(A2, "bw")`)* | High-contrast black-and-white publication reaction scheme |
| **Dark Slide / Dashboard White Ink** | `=KET2IMG(A2, "#0F172A", "white")` | Crisp white arrows, bonds, and conditions over dark backgrounds |
| **Legacy Excel (2016–2021)** | `=KET2IMG.FLOAT(A2, "", "bw")` | Cell-anchored floating reaction image (`xlMoveAndSize`) |

## 3. Extracting Data from Single-Molecule KET Cells

When a cell contains a single molecule stored as KET JSON (e.g., drawn with custom atom positions or explicit stereowedges in Ketcher), you can also query its descriptors directly:

* **Formula / MW / Exact Mass:** `=KET2FORMULA(A2)`, `=KET2MW(A2)`, `=KET2EXACTMASS(A2)`
* **Identifiers & Name:** `=KET2SMILES(A2)`, `=KET2NAME(A2)`, `=KET2INCHI(A2)`, `=KET2INCHIKEY(A2)`
* **LogP, TPSA & 3D Parity:** `=KET2LOGP(A2)`, `=KET2TPSA(A2)`, `=KET2HEAVY(A2)`, `=KET2RINGS(A2)`, `=KET2AROMATIC(A2)`, `=KET2FSP3(A2)`, and `=KET.MATCH(A2, "smarts")` *(full 1:1 parity with `SMILES2*` and `SMILES.MATCH`)*

## Related Guides

- [**Styles & Highlights**](/excel/styles-reactions) — Complete list of shared `[bg]`, `[style]`, and `[transform]` keywords across all 8 image formulas
- [**SMILES, InChI**](/excel/structures) — Multi-row SMILES/InChI tables and double-click editing
- [**Ketcher 2D Sketcher Manual**](/editor/) — Toolbar shortcuts for reaction arrows, atom-mapping, and stereocenters
