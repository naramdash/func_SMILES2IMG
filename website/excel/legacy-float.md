# Legacy Excel (`.FLOAT`)

Native in-cell picture formulas (`=SMILES2IMG`, `=NAME2IMG`) require **Microsoft 365 or Excel 2024+**. On **Excel 2016, 2019, and 2021**, append **`.FLOAT`** to render cell-anchored floating picture shapes instead.

<FormulaTable
  title="Excel 2016–2021 (.FLOAT) Sheet"
  :columns='["SMILES / Input", "Formula"]'
  :rows='[
    { input: "CCO", formula: "=SMILES2IMG.FLOAT(A2)", desc: "Cell-anchored floating PNG from SMILES", out: "xlMoveAndSize" },
    { input: "", formula: "=NAME2IMG.FLOAT(\"Caffeine\")", desc: "Standalone floating structure from Name", out: "xlMoveAndSize" }
  ]'
/>

<FeatureMedia id="excel-legacy-float" />

## 1. `.FLOAT` Formula Reference

| Modern Excel (365 / 2024+) | Legacy Excel (2016 / 2019 / 2021) | Example |
| :--- | :--- | :--- |
| `=SMILES2IMG(A2, [style], [highlight])` | `=SMILES2IMG.FLOAT(A2, [style], [highlight])` | `=SMILES2IMG.FLOAT(A2)` |
| `=NAME2IMG(name, [style], [highlight])` | `=NAME2IMG.FLOAT(name, [style], [highlight])` | `=NAME2IMG.FLOAT("Caffeine")` |
| `=SMILES2IMG(INCHI2SMILES(A2), ...)` | `=SMILES2IMG.FLOAT(INCHI2SMILES(A2), ...)` | `=SMILES2IMG.FLOAT(INCHI2SMILES(A2))` |

## 2. How `.FLOAT` Shapes Behave

* Shapes are anchored to their host cell (`xlMoveAndSize`), so resizing row height or column width scales the structure cleanly while keeping aspect ratio locked.
* All shared `key=value` `[style]` tokens (`"theme=bw"`, `"theme=dark bg=#1E293B"`, `"label=num,stereo"`, `"ink=#1E40AF"`, `"rot=90"`) and the 3rd `[highlight]` SMARTS argument work identically to the in-cell formulas.
* All 16 scalar property, substructure search, and bridge formulas (`=SMILES2MW`, `=SMILES2LOGP`, `=SMILES2TPSA`, `=SMILES.MATCH`, `=NAME2SMILES`, `=INCHI2SMILES`, `=INCHI2INCHIKEY`, etc.) return standard Excel numbers/text and work on **every Excel version (2016–365)** without `.FLOAT`.
* **Need a cell-independent 2D diagram instead of a formula?** Use **`[SMILES]` ➔ `[Insert / Edit Structure ∨]` ➔ `[Insert Freeform 2D Picture (KET)]`** to insert a standalone `xlFreeFloating` picture (ideal for ELN reaction banners, R-group scaffolds, and annotated multi-step diagrams on any Excel version 2016–365).

## Related Guides

- [**SMILES, InChI**](/excel/structures) — Multi-row structure tables and double-click Ketcher editing
- [**Styles & Highlights**](/excel/styles-reactions) — Shared styling keywords across all `...2IMG` and `.FLOAT` functions
- [**Image Sizing & .FLOAT**](/excel/troubleshooting/image-sizing) — Resizing cells and sharing `.xlsx` workbooks cleanly
