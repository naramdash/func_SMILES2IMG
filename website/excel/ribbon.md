# Ribbon, Context Menus, Diagnostics

Complete command reference for the Excel **`[SMILES]`** ribbon tab, the 3-level **`Chemical Structure`** right-click context menus, and the **`Diagnostics`** parser log window.

<FeatureMedia id="excel-ribbon-tools" />

## 1. Top `[SMILES]` Ribbon Commands

| Ribbon Group | Button / Menu | What It Does in Excel |
| :--- | :--- | :--- |
| **Insert Structure** | `Insert / Edit Structure ∨` *(Split Button)* | Primary click opens Ketcher 2D to write `=SMILES2IMG("...")` into the active cell (or edits a selected floating 2D picture in place). If non-SMILES elements (text, multi-step arrows, R-groups, brackets) are drawn, prompts Yes/No to insert as a standalone **Freeform 2D Picture (KET)** without discarding your drawing. Click the **`∨`** dropdown for **`Insert / Edit Cell Formula (=SMILES2IMG)`** or **`Insert Freeform 2D Picture (KET)`** (standalone `xlFreeFloating` picture not bound to a cell formula) |
| | `3D Structure (Mol*)` | Opens Mol\* 3D (loads local `.pdb`/`.cif` offline; when `Online Lookup` is `ON`, auto-loads any 4-character PDB ID in the active cell) to insert a `.glb` 3D model or `.png` picture |
| | `Paste Structure` | Converts active-cell plain text first (falling back to clipboard — supports SMILES, InChI, CDXML, Molfile, or KET), supports multi-row 1-column batch formula insertion into an empty adjacent column (`=SMILES2IMG`, `=NAME2IMG`, or `=SMILES2IMG(INCHI2SMILES(...))`), offers Yes/No fallback to insert non-SMILES KET/CDXML diagrams as a **Freeform 2D Picture (KET)**, and offers a 1-click prompt to enable `Online Lookup` if an unlisted chemical name is pasted while offline |
| **Structure Tools** | `Copy SMILES ∨` *(Split Button)* | Primary click copies canonical SMILES from the selected formula cell or picture; click the **`∨`** dropdown for **`Copy InChI`** or **`Copy InChIKey`** (27-char deduplication hash) |
| | `Copy SVG ∨` *(Split Button)* | Primary click copies WYSIWYG vector SVG graphics + XML text honoring your cell's active `[style]`/`[highlight]` for Illustrator, Inkscape, or Office; click the **`∨`** dropdown for **`Copy CDXML (ChemDraw)`** or **`Copy KET (Ketcher)`** |
| | `Molecule Info` | Copies individual properties, 12-column TSV/Markdown/Multi-Line summaries, or opens the instant local Molecule Info dialog (with explicit opt-in `[Lookup Name on PubChem]`, SVG/PNG preview copy & salt notice) |
| | `Style Presets ∨` *(Split Button)* | Primary click opens the live-preview **Style Editor** (13 `[style]` keys + `[highlight]`; also via Right-Click ➔ **`Edit Style...`**); click the **`∨`** dropdown for 6 lossless presets (`Standard Color`, `ACS Journal (1996 B&W)`, `Patent (Bold B&W)`, `Presentation (Bold Color)`, `Dark Slide (Pure White)`, `Dark Slide (Pastel Color)`) + `Customize Style... (Preview)` |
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

- [**Style Presets, TSV, 3D**](/excel/tools-export) — Practical workflows for lossless sheet styling, 12-column TSV copy, and 3D PDB models
- [**Formula Errors**](/excel/troubleshooting/formula-errors) — Troubleshooting guide for `#NAME?`, `#VALUE!`, and `#N/A` codes
