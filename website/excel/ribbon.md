# Ribbon, Context Menus, Diagnostics

Complete command reference for the Excel **`[SMILES]`** ribbon tab, the 3-level **`Chemical Structure`** right-click context menus, and the **`Diagnostics`** parser log window.

<FeatureMedia id="excel-ribbon-tools" />

## 1. Top `[SMILES]` Ribbon Commands

| Ribbon Group | Button / Menu | What It Does in Excel |
| :--- | :--- | :--- |
| **Insert Structure** | `Insert / Edit (SMILES)` | Opens Ketcher 2D and writes `=SMILES2IMG("...")` into the active cell (supports single molecules and single-arrow `>>` reactions; warns and blocks non-SMILES canvas drawings while keeping Ketcher open) |
| | `Insert / Edit (InChI)` | Opens Ketcher 2D and writes `=INCHI2IMG("...")` into the active cell (single molecules only; warns if a reaction or non-InChI annotation is drawn) |
| | `3D Structure (Mol*)` | Opens Mol\* 3D (loads local `.pdb`/`.cif` offline; when `Online Lookup` is `ON`, auto-loads any 4-character PDB ID in the active cell) to insert a `.glb` 3D model or `.png` picture |
| | `Paste Structure` | Converts active-cell plain text first (falling back to clipboard — supports SMILES, InChI, CDXML, Molfile, or KET that cleanly converts to SMILES), supports multi-row 1-column batch formula insertion into an empty adjacent column, warns on non-SMILES canvas drawings, and offers a 1-click prompt to enable `Online Lookup` if an unlisted chemical name is pasted while offline |
| **Structure Tools** | `Copy SMILES` / `Copy InChI` | Extracts canonical SMILES or IUPAC InChI from the selected formula cell or picture |
| | `Copy SVG ∨` *(Split Button)* | Primary click copies lossless vector SVG graphics + XML text for Illustrator, Inkscape, or Office; click the **`∨`** dropdown for **`Copy CDXML (ChemDraw)`** or **`Copy KET (Ketcher)`** |
| | `Molecule Info` | Copies individual properties, 12-column TSV/Markdown/Multi-Line summaries, or opens the instant local Molecule Info dialog (with explicit opt-in `[Lookup Name on PubChem]`, SVG/PNG preview copy & salt notice) |
| | `Batch Style` | Losslessly updates `Standard Color`, `Publication B&W`, `White Background`, or `Dark Mode` while preserving `label=`, `weight=`, `size=`, `rot=`, `align=`, `hl-color=`, and the 3rd `[highlight]` argument |
| **Network** | `Online Lookup` *(Toggle, default `OFF`)* | Controls external PubChem, Mol\* remote PDB/AlphaFold, and GitHub update requests **per workbook** (saved inside `Workbook.CustomXMLParts`; opening an `ON` file shows a `func_SMILES2IMG` toast notice). Switching `OFF ➔ ON` clears negative caches and recalculates `#N/A` name-lookup formulas in that workbook *(locked `OFF` when `SMILES2IMG_OFFLINE=1` or GPO is set — [setup](/guide/enterprise-policy))* |
| **Diagnostics** | `Diagnostics` *(Menu)* | **`Show Diagnostics Log`** opens the parser & offline-policy diagnostics log window; **`Reset & Rebuild Image Cache`** clears and regenerates the workbook's hidden in-cell image store |
| **About** | `Online Docs` | Opens the official Excel documentation portal (`/excel/`) in your web browser |
| | `About func_SMILES2IMG` | Displays installed version, embedded engine versions, open-source licenses, **`Network & Privacy`** granular settings + `[Clear Local PubChem Cache]`, and update check |

## 2. Right-Click Context Menus (4 Targets)

Right-clicking a **worksheet cell** (`ContextMenuCell`), an **Excel Table (`ListRange`)**, a **floating or in-cell picture** (`ContextMenuPicture`), or a **drawing / 3D shape** (`ContextMenuShape`) exposes the **`Chemical Structure`** submenu:

![Excel Chemical Structure context menu](/images/excel-context-menu-guide.png)

## 3. Inspecting `#VALUE!` Syntax Errors with `Diagnostics`

When a cell formula returns `#VALUE!`, click **`[SMILES]` ➔ `[Diagnostics]`** on the ribbon. The log window records the failing formula function name and exact EPAM Indigo parser message (for example, `SMILES2IMG: Indigo: unclosed ring #1`), allowing you to pinpoint malformed SMILES, InChI, or SMARTS strings (or mismatched format inputs such as passing InChI/KET/CDXML into `=SMILES2*`) quickly.

<FeatureMedia id="excel-diagnostics-dialog" />

## Related Guides

- [**Batch Style, TSV, 3D**](/excel/tools-export) — Practical workflows for lossless sheet styling, 12-column TSV copy, and 3D PDB models
- [**Formula Errors**](/excel/troubleshooting/formula-errors) — Troubleshooting guide for `#NAME?`, `#VALUE!`, and `#N/A` codes
