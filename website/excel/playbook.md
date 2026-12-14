# Excel Playbook (`.xlsx`)

Practice all 22 Excel chemical formulas, physicochemical & 3D screening tables, SMARTS scaffold highlighting, Reaction SMILES schemes, and offline reference sheets directly inside Microsoft Excel—no web documentation required.

<PlaybookPreview app="excel" />

::: tip How to Use This Playbook
1. Make sure **`func_SMILES2IMG`** is installed ([Installation](/guide/install)).
2. Download <a href="/func_SMILES2IMG/examples/func_SMILES2IMG_Excel_Playbook.xlsx" download="func_SMILES2IMG_Excel_Playbook.xlsx"><strong>func_SMILES2IMG_Excel_Playbook.xlsx (.xlsx)</strong></a> and open it directly in **Microsoft Excel**.
3. Follow one of the recommended practice tracks below, or copy the ready-made stoichiometry and SAR templates straight into your own lab workbooks.
:::

## Recommended Practice Tracks

| Track | Tabs to Open | Key Walkthrough Tasks |
| :--- | :--- | :--- |
| **1. First-Time Quickstart** | `0. Start Here` ➔ `1. Structure Rendering` | Edit a SMILES/Name cell, resize row height, and **double-click** a structure cell to edit in **Ketcher 2D** |
| **2. Organic Synthesis Lab (ELN)** | `6. Reaction SMILES` ➔ `7. Real-World Workflows` | Double-click a `=SMILES2IMG` reaction scheme (`>>` / `>H+>`) to edit in Ketcher and auto-calculate reagent masses (`mg`) and `% yield` from `=SMILES2MW` |
| **3. Medicinal Chemistry & SAR** | `2. Properties & 3D` ➔ `3. SAR & SMARTS` | Change the query SMARTS cell (`$B$3`) to watch `=SMILES.MATCH`, red substructure highlights (`[highlight]`), and LogP / TPSA triage metrics update live |

## Sheet-by-Sheet Breakdown (10 Tabs)

| Sheet Tab | What You Can Practice & Copy | Key Formulas / Features |
| :--- | :--- | :--- |
| **`0. Start Here`** | Interactive sandbox & 10-tab learning roadmap | Top 10 live formulas & double-click editing |
| **`1. Structure Rendering`** | Render 2D structures from common names, CAS numbers, SMILES, and bridged IUPAC InChI | `=SMILES2IMG`, `=SMILES2IMG(NAME2SMILES(...))`, `=SMILES2IMG(CAS2SMILES(...))`, `=SMILES2IMG(INCHI2SMILES(...))` |
| **`2. Properties & 3D`** | 15-column medicinal chemistry screening table + live `AVERAGE` / `COUNTIF` KPI row | `=SMILES2FORMULA`, `=SMILES2MW`, `=SMILES2LOGP`, `=SMILES2TPSA`, `=SMILES2FSP3` |
| **`3. SAR & SMARTS`** | Editable query SMARTS (`$B$3`), red scaffold highlighting, LogP/TPSA triage & 12-group SMARTS dictionary | `=SMILES.MATCH`, `=SMILES2TPSA`, `=SMILES2IMG(C5, , $B$3)` |
| **`4. Notation Conversions`** | Cross-notation standardization, bidirectional CAS bridges & automatic duplicate detection via `InChIKey` | `=CAS2SMILES`, `=SMILES2CAS`, `=CAS2NAME`, `=NAME2CAS`, `=SMILES2INCHIKEY`, `=INCHI2SMILES` |
| **`5. Styles & Transforms`** | 20 `key=value` presets: ACS B&W, Dark Mode, custom ink, NMR numbers, stereo, alignment & rotations | `"theme=bw"`, `"theme=dark bg=#1E293B"`, `"ink=#1E40AF"`, `"label=num,stereo"`, `"align=..."`, `"rot=90"` |
| **`6. Reaction SMILES`** | Aspirin, Paracetamol, Fischer esterification (`>H+>`), amide & Suzuki reaction SMILES + InChI bridge workflow | `=SMILES2IMG` (`>>`, `>agent>`, `theme=bw`, `[highlight]`), `=INCHI2SMILES`, double-click Ketcher editing |
| **`7. Real-World Workflows`** | Copy-ready Organic Stoichiometry Scale-Up calculator (`mg` & `% yield`) + Hit-to-Lead MPO Triage | Live `=SMILES2MW(C6)*H6` scaling & `IF(AND(...))` candidate scoring |
| **`8. Legacy Excel (.FLOAT)`** | Cell-anchored floating picture shapes for Excel 2016, 2019, and 2021 compatibility | `=SMILES2IMG.FLOAT` (direct & `NAME2SMILES` / `INCHI2SMILES` bridges) |
| **`9. Ribbon & Reference`** | Complete `[SMILES]` Ribbon & 3-level context menu map, all 22 UDFs & error fixes | Full offline desktop reference (`#N/A`, `#VALUE!`, `#NAME?`) |

## Related Guides

- [**All 22 Functions**](/excel/formulas) — Full parameter reference, data types, and shared styling tokens
- [**SMILES, InChI**](/excel/structures) · [**Names, Solvents, CAS**](/excel/name-cas) — Step-by-step setup for structure tables and name-only lookups
- [**Interactive Playbooks Hub**](/guide/playbooks) — Compare all three Office Playbooks ([Word .docx](/word/playbook) · [PowerPoint .pptx](/powerpoint/playbook))
