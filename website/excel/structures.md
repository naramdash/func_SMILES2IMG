# SMILES & InChI Bridge Structure Images

Render high-resolution 2D molecular structures directly inside Excel cells from **SMILES strings (`=SMILES2IMG`)**—or bridge **IUPAC InChI columns via `=SMILES2IMG(INCHI2SMILES(B3))`**—scaling sharply with row height and sorting cleanly alongside table rows.

<FormulaTable
  title="SMILES & InChI Bridge Rendering Sheet"
  :columns='["Compound", "SMILES / InChI", "Formula"]'
  :rows='[
    { cells: ["Ethanol", "CCO", "=SMILES2IMG(B2)"], desc: "Render in-cell 2D structure from SMILES (Col B)", out: "2D Ethanol" },
    { cells: ["Ethanol", "InChI=1S/C2H6O/c1-2-3/h3H,2H2,1H3", "=SMILES2IMG(INCHI2SMILES(B3))"], desc: "Bridge IUPAC InChI (Col B) via INCHI2SMILES into SMILES2IMG", out: "2D Ethanol" }
  ]'
/>

<FeatureMedia id="excel-formula-table" />

## 1. Unified Image Syntax (`SMILES` & `InChI` Bridge)

`=SMILES2IMG` uses the **3-argument signature `(smiles, [style], [highlight])`** and runs 100% locally offline:

| Input Column | Modern Excel (365 / 2024+) | Legacy Excel (2016–2021) | Notes |
| :--- | :--- | :--- | :--- |
| **SMILES / Reaction (`>>`)** | `=SMILES2IMG(B2, [style], [highlight])` | `=SMILES2IMG.FLOAT(...)` | Strictly accepts SMILES & single-arrow Reaction SMILES (`>>`, `>agent>`); returns `#VALUE!` on InChI, KET, or CDXML |
| **IUPAC InChI** (`InChI=1S/...`) | `=SMILES2IMG(INCHI2SMILES(C2), [style], [highlight])` | `=SMILES2IMG.FLOAT(INCHI2SMILES(C2), ...)` | Decodes PubChem/ChEMBL/NIST InChI strings cleanly via `=INCHI2SMILES()` into the unified SMILES pipeline |

## 2. Build a Multi-Row Structure Table

1. Enter compound names in column `A` and SMILES strings in column `B` (e.g., Aspirin `CC(=O)Oc1ccccc1C(=O)O`).
2. Type `=SMILES2IMG(B2)` (or `=SMILES2IMG(INCHI2SMILES(B2))` for an InChI column) in `C2` and press <kbd>Enter</kbd> (on Excel 2016–2021, append **`.FLOAT`**).
3. Set **row height** (`62–80 pt` recommended) and widen column `C`—the structure scales while locking bond aspect ratio and stays locked to its row when filtering or sorting.
4. Drag the fill handle down to render hundreds of compounds at once.

## 3. Sketch, Paste & Double-Click to Edit

| Action | How to Do It | Result |
| :--- | :--- | :--- |
| **Draw a Molecule** | Select a cell ➔ **`[SMILES]` ➔ `[Insert / Edit Structure]`** ➔ sketch in Ketcher ➔ <kbd>Ctrl</kbd> + <kbd>Enter</kbd> | Writes `=SMILES2IMG("...")` directly into the cell; warns & keeps Ketcher open if non-SMILES canvas objects are drawn |
| **Paste Structure** | Copy SMILES/InChI/CDXML/Molfile/Name/CAS text or select a cell/column ➔ **`[SMILES]` ➔ `[Paste Structure]`** | Writes `=SMILES2IMG(...)`, `=NAME2IMG(...)`, or `=SMILES2IMG(INCHI2SMILES(...))` directly; blocks non-SMILES KET/CDXML canvas drawings with a warning and confirms ambiguous short words |
| **In-Place Re-Editing** | **Double-click** any rendered structure cell or `.FLOAT` picture | Reopens **Ketcher 2D** with the molecule preloaded (ambiguous plain words are skipped when preloading empty cells) |

## Related Guides

- [**Names, Solvents, CAS**](/excel/name-cas) — Render `Aspirin`, `THF`, `DMSO`, or `"50-78-2"` directly with `=NAME2IMG` (built-in offline dictionary + 30-day local PubChem cache; invalid CAS check digits rejected locally)
- [**Reaction SMILES**](/excel/reactions) — Render single-arrow organic reaction schemes (`>>`, `>reagent>`) cleanly inside cells with `=SMILES2IMG`
- [**Styles & Highlights**](/excel/styles-reactions) — Customize `key=value` `[style]` (`"theme=bw"`, `"label=num,stereo"`, `"rot=90"`) and 3rd-arg `[highlight]` SMARTS
- [**Legacy Excel (.FLOAT)**](/excel/legacy-float) — Cell-anchored shapes for Excel 2016, 2019, and 2021
