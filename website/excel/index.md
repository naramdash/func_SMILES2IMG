# Excel Overview

Use **`func_SMILES2IMG`** in Microsoft Excel to render crisp 2D chemical structures inside cells, compute molecular properties and 3D complexity locally across rows, and screen compound libraries with SMARTS.

<FeatureMedia id="excel-overview" />

::: tip Download the 10-Tab Self-Contained Excel Playbook
Practice all 22 formulas, organic stoichiometry calculators, SAR dashboards, and offline reference tables directly inside Excel—no separate web documentation required:  
<a href="/func_SMILES2IMG/examples/func_SMILES2IMG_Excel_Playbook.xlsx" download="func_SMILES2IMG_Excel_Playbook.xlsx"><strong>func_SMILES2IMG_Excel_Playbook.xlsx</strong></a> · [See 10-tab breakdown & recommended tracks →](/excel/playbook)
:::

## Quick Start

Click **Copy All** and paste into cell **`A1`** in Excel (or click any row to copy its input + formula; on **Excel 2016–2021**, append `.FLOAT`—e.g., `=SMILES2IMG.FLOAT(A2)`):

<FormulaTable
  title="Quick Start Sheet"
  :columns='["SMILES / Input", "Formula"]'
  :rows='[
    { input: "CCO", formula: "=SMILES2IMG(A2)", desc: "Render 2D structure from SMILES in A2", out: "2D Ethanol" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2MW(A3)", desc: "Calculate molecular weight locally", out: "180.16" },
    { input: "", formula: "=SMILES2IMG(NAME2SMILES(\"Aspirin\"))", desc: "Standalone 2D structure from Name or CAS # via bridge", out: "2D Aspirin" }
  ]'
/>

Increase **row height** (`62–80 pt`) and **column width** to scale the molecule cleanly with locked aspect ratio. **Double-click** any rendered cell to reopen the offline **Ketcher 2D** editor and edit in place.

## 3 Ways to Work in Excel

| Method | How It Works | Best For |
| :--- | :--- | :--- |
| **Cell Formulas** | `=SMILES2IMG(B2)`, `=SMILES2IMG(NAME2SMILES(A2))`, `=SMILES2MW(B2)` | Automated tables across rows that sort and filter cleanly |
| **Top `[SMILES]` Ribbon** | **`[Insert / Edit In-cell]`**, **`[Insert / Edit Float]`**, **`[3D Structure (Mol*)]`**, **`[Paste Structure]`** | Sketching cell formulas (`=SMILES2IMG`) or standalone floating KET reaction banners/scaffolds, clipboard conversion, or 3D PDB models |
| **Mouse Actions** | **Double-click** to edit in-place; **Right-click** ➔ `Chemical Structure` | Direct structure edits, vector SVG/CDXML/KET copy, or opening `Molecule Info` |

::: info Microsoft 365 / Excel 2024+ vs. Excel 2016–2021 (`.FLOAT`)
* **Microsoft 365 / Excel 2024+:** `=SMILES2IMG(B2)` creates native **in-cell images** that sort and filter with table rows (bridge Name/CAS and InChI columns via `=SMILES2IMG(NAME2SMILES(A2))` and `=SMILES2IMG(INCHI2SMILES(C2))`).
* **Excel 2016 / 2019 / 2021:** Append **`.FLOAT`** (`=SMILES2IMG.FLOAT(A2)`) to create cell-anchored floating shapes (`xlMoveAndSize`). All property and SAR formulas (`=SMILES2MW`, `=SMILES.MATCH`, etc.) work identically on every Excel version without `.FLOAT`. See [Legacy Excel (.FLOAT)](/excel/legacy-float).
:::

## Explore by Section

| Section | Pages | Key Formulas & Ribbon Tools |
| :--- | :--- | :--- |
| **Getting Started** | [**Playbook (.xlsx)**](/excel/playbook) · [**Use Cases**](/excel/use-cases) · [**All 22 Functions**](/excel/formulas) | Unified `=<INPUT>2<OUTPUT>` map, 6 lab scenarios & 10-tab workbook |
| **Structure Images** | [**SMILES & InChI Bridge**](/excel/structures) · [**Names, Solvents, CAS**](/excel/name-cas) · [**Reaction SMILES**](/excel/reactions) · [**Styles & Highlights**](/excel/styles-reactions) | `=SMILES2IMG`, `=SMILES2IMG.FLOAT`, `=NAME2SMILES`, `=CAS2SMILES`, `=INCHI2SMILES` |
| **Properties & 3D** | [**Formula, MW, Exact Mass**](/excel/properties) · [**LogP, TPSA & 3D**](/excel/lipinski-adme) | `=SMILES2MW`, `=SMILES2LOGP`, `=SMILES2TPSA`, `=SMILES2FSP3` |
| **SAR & Identifiers** | [**Substructure Search**](/excel/sar) · [**Identifier Conversion**](/excel/data-sdf) | `=SMILES.MATCH`, `=CAS2SMILES`, `=SMILES2CAS`, `=CAS2NAME`, `=NAME2CAS`, `=SMILES2INCHIKEY` |
| **Sheet Tools & 3D** | [**Style Presets, TSV, 3D**](/excel/tools-export) · [**Ribbon & Context Menus**](/excel/ribbon) | `[Copy SMILES ∨]`, `[Copy SVG ∨]`, `[Style Presets ∨]`, `[3D Structure (Mol*)]` |
