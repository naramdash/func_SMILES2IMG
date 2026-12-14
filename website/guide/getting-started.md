# Getting Started

Once **`func_SMILES2IMG`** is installed and the **`[SMILES]`** ribbon tab is visible, try rendering your first molecule in Excel, Word, or PowerPoint.

## 1. Microsoft Excel — First Formula (`=SMILES2IMG` & `=NAME2SMILES`)

Paste either formula below into any empty cell and press <kbd>Enter</kbd> (on **Excel 2016–2021**, append **`.FLOAT`**, e.g. `=SMILES2IMG.FLOAT(NAME2SMILES("Aspirin"))`):

```text
=SMILES2IMG(NAME2SMILES("Aspirin"))
```
```text
=SMILES2IMG("CN1C=NC2=C1C(=O)N(C(=O)N2C)C")
```

Increase the row height (e.g. `62–80 pt`) and column width—the structure scales automatically with its aspect ratio locked. **Double-click** any structure cell to edit it in the built-in Ketcher 2D sketcher.

<FeatureMedia id="excel-overview" />

::: tip Download Self-Contained Office Playbooks
Prefer practicing hands-on directly inside Excel, Word, or PowerPoint? Visit [Interactive Playbooks](/guide/playbooks) to download all three self-contained playbooks (`.xlsx`, `.docx`, `.pptx`).
:::

## 2. Microsoft Word — Insert & Re-Edit in Place

1. Place your cursor in prose or inside a compound summary table.
2. Click **`[SMILES]` ➔ `[Insert / Edit Structure]`** on the top ribbon.
3. Sketch your molecule or reaction in Ketcher and press <kbd>Ctrl</kbd> + <kbd>Enter</kbd> to insert inline. **Double-click** it anytime later to modify in place without breaking table column widths.

<FeatureMedia id="word-overview" />

## 3. Microsoft PowerPoint — Dark Mode & 3D Slides

Insert alpha-transparent white-ink structures onto dark presentation templates, convert textboxes containing SMILES/names with **`[Paste Structure]`**, or embed 360°-rotatable 3D protein models via **`[3D Structure (Mol*)]`**.

<FeatureMedia id="powerpoint-overview" />

## 4. Pick Your Dedicated App Guide

- [**Excel Guide**](/excel/) — Structure tables, Name/CAS lookup, LogP/TPSA/3D screening, SAR matching, and all 22 formulas
- [**Word Guide**](/word/) — Inline manuscript structures, fixed-width SAR tables, KET reaction schemes, Mol\* 3D figures, and ACS B&W submission
- [**PowerPoint Guide**](/powerpoint/) — Dark-mode structure cards, TextBox conversion, synthesis slides, and 360°-rotatable 3D proteins
- **[Editor — Ketcher 2D, Mol\* 3D, Export](/editor/)** — Master the 2D sketcher, 3D protein viewer, ACS B&W Style Presets, and lossless SVG/CDXML/KET copy
