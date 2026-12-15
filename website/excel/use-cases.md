# Excel Use Cases

Explore 6 practical ways **`func_SMILES2IMG`** turns Microsoft Excel into a self-contained chemistry workbench—with copy-ready multi-column sheets you can paste straight into cell `A1`.

| Use Case | What You Can Do | Key Tool |
| :--- | :--- | :--- |
| [**1. Synthesis ELN & Stoichiometry**](#synthesis-eln) | Auto-fill SMILES, structures, MW, and mg weights from names or CAS | `=NAME2SMILES`, `=SMILES2MW` |
| [**2. Hit-to-Lead SAR Triage**](#sar-triage) | Highlight query scaffolds and screen transparent ADME thresholds live | `=SMILES.MATCH`, `[highlight]` |
| [**3. Reagent & Library Deduplication**](#deduplication) | Normalize vendor SMILES variations into `InChIKey` for `COUNTIF` & `XLOOKUP` | `=SMILES2INCHIKEY` |
| [**4. Style Presets & Office Handoff**](#office-handoff) | Restyle screened tables in one click and reuse structures in Word/PPT | `[Style Presets]`, `[Copy SMILES ∨]` |
| [**5. R-Group Analog Enumeration**](#rgroup-enumeration) | Swap R-groups with `SUBSTITUTE` and preview analog structures & properties offline | `=SUBSTITUTE`, `=SMILES2IMG` |
| [**6. Dynamic Lead Comparison & FILTER**](#dynamic-comparison) | Compare in-cell structure images dynamically via `XLOOKUP` and `FILTER` (365+) | `=XLOOKUP`, `=FILTER` |

---

## 1. Synthesis ELN & Stoichiometry {#synthesis-eln}

Eliminate switching between ChemDraw, PubChem, and manual weight calculators during reaction setup. Sketch your reaction scheme banner at the top via **`[SMILES]` ➔ `[Insert / Edit In-cell]`** (cell formula `=SMILES2IMG` for single-arrow `>>` reactions) or **`[Insert / Edit Float]`** (standalone floating KET banner for annotated catalysts/temperatures independent of column widths), then type reagent names or CAS numbers in column `A` to auto-populate SMILES, structures, live numeric `MW`, and `mg` weighing values.

<FeatureMedia id="excel-usecase-eln-stoichiometry" />

1. Paste the table below into **`A1`** (append **`.FLOAT`** to `=SMILES2IMG` on Excel 2016–2021).
2. Adjust the scale in `E2` (`5.0` mmol) to recalculate every reagent weight (`F2:F4`) immediately.
3. Click **`[SMILES]` ➔ `[Insert / Edit Float]`** (for annotated multi-step banners) or **`[Insert / Edit In-cell]`** (for a single-arrow `>>` cell formula) to place a double-click-editable reaction scheme above the table.

<FormulaTable
  title="ELN Stoichiometry Calculator Sheet"
  :columns='["Reagent / CAS", "SMILES", "Structure", "MW", "mmol", "Mass (mg)"]'
  :rows='[
    { cells: ["Salicylic Acid", "=NAME2SMILES(A2)", "=SMILES2IMG(B2)", "=SMILES2MW(B2)", "5.0", "=ROUND(D2*E2, 1)"], desc: "Limiting reagent (1.0 eq)", out: "690.6 mg" },
    { cells: ["Acetic Anhydride", "=NAME2SMILES(A3)", "=SMILES2IMG(B3)", "=SMILES2MW(B3)", "=E2*1.5", "=ROUND(D3*E3, 1)"], desc: "Excess reagent (1.5 eq)", out: "765.7 mg" },
    { cells: ["50-78-2", "=NAME2SMILES(A4)", "=SMILES2IMG(B4)", "=SMILES2MW(B4)", "=E2", "=ROUND(D4*E4, 1)"], desc: "Theoretical Aspirin product", out: "900.8 mg" }
  ]'
/>

* **Next:** [**Formula, MW, Exact Mass**](/excel/properties) · [**Reaction SMILES**](/excel/reactions) · Playbook **Tab 6 & Tab 7**

---

## 2. Hit-to-Lead SAR Triage {#sar-triage}

Point every analog row to a single query scaffold cell (`$B$2`) so editing one SMARTS pattern updates substructure flags, color-highlighted 2D structures, and MW/LogP triage tiers across your entire screening table simultaneously.

<FeatureMedia id="excel-sar-screening" />

1. Paste the sheet below at **`A1`** (`$B$2` holds the editable query SMARTS `c1ccncc1`).
2. Edit `$B$2` (e.g., change to `c1ccccc1`) to watch columns `C:E` re-flag and re-highlight automatically.
3. Use Excel **Sort & Filter**—native in-cell structures stay locked to their rows on Microsoft 365 / Excel 2024+.

<FormulaTable
  title="Dynamic Query SAR Triage Sheet"
  :columns='["Target SMILES", "Query ($B$2)", "Match", "Highlighted 2D", "Priority Tier"]'
  :rows='[
    { cells: ["CC(=O)Oc1ccccc1C(=O)O", "c1ccncc1", "=SMILES.MATCH(A2, $B$2)", "=SMILES2IMG(A2, , $B$2)", "=IF(AND(SMILES2MW(A2)<=500, SMILES2LOGP(A2)<=4, SMILES.MATCH(A2, $B$2)), \"Priority\", \"Monitor\")"], desc: "Aspirin vs. pyridine query", out: "Monitor" },
    { cells: ["CN1CCCC1c2cccnc2", "", "=SMILES.MATCH(A3, $B$2)", "=SMILES2IMG(A3, , $B$2)", "=IF(AND(SMILES2MW(A3)<=500, SMILES2LOGP(A3)<=4, SMILES.MATCH(A3, $B$2)), \"Priority\", \"Monitor\")"], desc: "Nicotine matches $B$2 scaffold", out: "Priority" }
  ]'
/>

* **Next:** [**Substructure Search**](/excel/sar) · [**LogP, TPSA & 3D**](/excel/lipinski-adme) · Playbook **Tab 2 & Tab 3**

---

## 3. Reagent & Library Deduplication {#deduplication}

Chemical vendors and papers often write the exact same molecule with different SMILES atom orderings (`c1ccccc1C(=O)O` vs. `O=C(O)c1ccccc1`). Generating the invariant 27-character **`InChIKey`** lets Excel detect duplicates via `COUNTIF`, merge tables via `XLOOKUP`, and clean master lists with **Remove Duplicates**.

<FeatureMedia id="excel-usecase-deduplication" />

1. Paste the sheet below at **`A1`** to compare two different SMILES writings of Benzoic acid alongside Aspirin.
2. Expand `COUNTIF($C$2:$C$4, C2)>1` across all rows to flag chemically identical entries live.
3. Cross-join vendor pricing or assay data across sheets by matching the `InChIKey` column with `XLOOKUP`.

<FormulaTable
  title="InChIKey Deduplication Sheet"
  :columns='["Input SMILES / Name", "Canonical SMILES", "InChIKey", "Duplicate Flag"]'
  :rows='[
    { cells: ["c1ccccc1C(=O)O", "=INCHI2SMILES(SMILES2INCHI(A2))", "=SMILES2INCHIKEY(A2)", "=IF(COUNTIF($C$2:$C$4, C2)>1, \"Duplicate\", \"Unique\")"], desc: "Benzoic acid (ring-first SMILES)", out: "Duplicate" },
    { cells: ["O=C(O)c1ccccc1", "=INCHI2SMILES(SMILES2INCHI(A3))", "=SMILES2INCHIKEY(A3)", "=IF(COUNTIF($C$2:$C$4, C3)>1, \"Duplicate\", \"Unique\")"], desc: "Same molecule (carboxyl-first)", out: "Duplicate" },
    { cells: ["Aspirin", "=NAME2SMILES(A4)", "=SMILES2INCHIKEY(B4)", "=IF(COUNTIF($C$2:$C$4, C4)>1, \"Duplicate\", \"Unique\")"], desc: "Resolved from name", out: "Unique" }
  ]'
/>

* **Next:** [**Names, Solvents, CAS**](/excel/name-cas) · [**Identifier Conversion**](/excel/data-sdf) · Playbook **Tab 4**

---

## 4. Style Presets & Office Handoff {#office-handoff}

Normalize screened compound sheets to journal or dark-mode themes in one click, then transfer publication-ready structures and property summaries directly to Word and PowerPoint without redrawing.

<FeatureMedia id="excel-ribbon-tools" />

1. **Apply Style Preset or Open Live Editor:** Filter down to top hits and click **`[SMILES]` ➔ `[Style Presets ∨]` ➔ `[ACS Journal (1996 B&W)]`** (or click **`[Style Presets]`** top button to customize all 13 keys with live preview) while preserving per-cell `label=`, `rot=`, `align=`, `hl-color=`, and the 3rd `[highlight]` argument.
2. **Copy Properties, SVG, CDXML & KET:** Right-click any molecule cell and choose **`Chemical Structure` ➔ `Molecule Info...`** for a 12-column TSV/Markdown summary. Use **`Copy PNG ∨`** for styled Illustrator/Inkscape SVG and **`Copy SMILES ∨`** for ChemDraw CDXML and Ketcher KET.
3. **Hand Off Without Redrawing:**
   - **To Word:** Copy filtered table rows into Word, or click **`[Copy SMILES]`** / **`[Copy SMILES ∨]` ➔ `[Copy KET]`** and run **`[Paste Structure]`** ([Word Use Cases](/word/use-cases)).
   - **To PowerPoint:** Paste hits onto slides with **`[Paste Structure]`**, then apply **`[Style Presets ∨]` ➔ `[Dark Slide (Pastel Color)]`** or **`[Dark Slide (Pure White)]`** ([PowerPoint Use Cases](/powerpoint/use-cases)).

* **Next:** [**Style Presets, TSV, 3D**](/excel/tools-export) · [**Ribbon & Context Menus**](/excel/ribbon) · Playbook **Tab 9**

---

## 5. R-Group Analog Enumeration {#rgroup-enumeration}

Simulate entire analog series inside Excel using native **`SUBSTITUTE`**—no Python or RDKit scripts required. Adding a single substituent SMILES fragment renders the analog and updates MW, Formula, LogP, and TPSA locally.

<FeatureMedia id="excel-usecase-rgroup-enumeration" />

1. Paste the enumeration table below at **`A1`** (`$B$2` holds the `[R]` scaffold template).
2. Add more SMILES fragments down column `A` (`Cl`, `OC`, `C#N`) and fill columns `C:F` downward.
3. Combine with `=SMILES2LOGP(C2)` or `=SMILES2TPSA(C2)` to spot ADME trade-offs before synthesis.

<FormulaTable
  title="R-Group Enumeration Sheet"
  :columns='["R-Group", "Template ($B$2)", "Analog SMILES", "2D Structure", "MW", "Formula"]'
  :rows='[
    { cells: ["O", "CC(=O)Nc1ccc([R])cc1", "=SUBSTITUTE($B$2, \"[R]\", A2)", "=SMILES2IMG(C2)", "=SMILES2MW(C2)", "=SMILES2FORMULA(C2)"], desc: "4-OH analog (Paracetamol)", out: "151.16 · C8H9NO2" },
    { cells: ["F", "", "=SUBSTITUTE($B$2, \"[R]\", A3)", "=SMILES2IMG(C3)", "=SMILES2MW(C3)", "=SMILES2FORMULA(C3)"], desc: "4-Fluoro analog", out: "153.16 · C8H8FNO" },
    { cells: ["C(F)(F)F", "", "=SUBSTITUTE($B$2, \"[R]\", A4)", "=SMILES2IMG(C4)", "=SMILES2MW(C4)", "=SMILES2FORMULA(C4)"], desc: "4-CF3 analog", out: "203.16 · C9H8F3NO" }
  ]'
/>

* **Next:** [**SMILES, InChI**](/excel/structures) · [**LogP, TPSA & 3D**](/excel/lipinski-adme)

---

## 6. Dynamic Lead Comparison & FILTER {#dynamic-comparison}

Because `=SMILES2IMG` returns a native **in-cell `CellImage`** on **Microsoft 365 / Excel 2024+**, native lookup and dynamic array formulas move the rendered structures themselves alongside numbers.

<FeatureMedia id="excel-usecase-dynamic-filter" />

1. **Dropdown Lead Comparator:** Use Excel **Data Validation** dropdowns in `B2` and `C2` pointing to compound names on a `Library` sheet, then pull each live structure cell with `=XLOOKUP(B2, Library!$A:$A, Library!$C:$C)` paired with `=SMILES.MATCH(B3, Library!$B$1)` and `ΔMW` / `ΔLogP` rows.
2. **Live Spilling `FILTER` Shortlist:** Combine property cutoffs into a dynamic shortlist whose images update automatically whenever thresholds change:
   ```text
   =FILTER(Library!A2:F200, (Library!E2:E200<=4.0)*(Library!F2:F200<=90))
   ```

::: info Microsoft 365 / Excel 2024+ Only
Moving rendered structure images through `XLOOKUP` or `FILTER` requires native in-cell pictures (`=SMILES2IMG`), not Excel 2016–2021 `.FLOAT` shapes.
:::

* **Next:** [**SMILES, InChI**](/excel/structures) · [**Substructure Search (SAR)**](/excel/sar)

---

## Next Steps

- [**Practice in the 10-Tab Excel Playbook (.xlsx)**](/excel/playbook) — Open live workbooks pre-loaded with all formulas above.
- [**Installation Guide**](/guide/install) — Install across Excel, Word, and PowerPoint with one PowerShell command.
