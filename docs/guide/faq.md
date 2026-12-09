# Frequently Asked Questions (FAQ)

Answers to common workflow questions about styling, vector SVG copy, property tables, and updates. Looking for a specific error fix? See [Installation Blocks](/guide/troubleshooting/install), [Missing Ribbon Tab](/guide/troubleshooting/ribbon-tab), [Document Sharing](/guide/troubleshooting/document-sharing), or app-specific troubleshooting for [Excel](/excel/troubleshooting/formula-errors), [Word](/word/troubleshooting/double-click), [PowerPoint](/powerpoint/troubleshooting/dark-slides), and [Editor](/editor/troubleshooting/webview2-loading).

## 1. Styling & Vector Graphics

### Q. How do I switch to ACS Black & White, Dark Mode, or a custom bond color?
* **Whole-Document Restyle:** In Excel, Word, or PowerPoint, click **`[SMILES]` ➔ `[Batch Style]`** on the ribbon to convert structures in your selection or document to **Publication B&W (ACS style)**, **Dark Mode (White Ink)**, **Standard Color**, or **White Background**.
* **Per-Formula Styling in Excel (Including Custom Ink Color):**
  - Black & White line art: `=SMILES2IMG(A2, "", "bw")`
  - Dark Mode (White Ink + Transparent BG): `=SMILES2IMG(A2, "trans", "white")`
  - Custom bond/atom ink color: `=SMILES2IMG(A2, "", "ink=#1e40af")`

### Q. Can I copy lossless vector graphics (`.svg`) or ChemDraw CDXML?
Yes! Select any molecule cell or picture and click **`[SMILES]` ➔ `[Copy SVG ∨]`** on the ribbon (primary click copies lossless vector SVG for Adobe Illustrator or Inkscape without pixelation; click the **`∨`** dropdown for **`Copy CDXML (ChemDraw)`** or **`Copy KET (Ketcher)`**; also available under right-click ➔ **`Chemical Structure`**).

## 2. Molecular Property Export

### Q. How do I copy Molecular Weight, Formula, LogP, and TPSA info into a table at once?
**Right-click** any molecule ➔ **`Chemical Structure` ➔ `Copy Molecule Info`** and choose your format:
* **`Copy All Summary (Text)`:** Copies a **2-row table (Headers + Data)**—ideal for starting a new table in Excel or Word.
* **`Copy as Excel Row (TSV Columns)`:** Copies **only the 12 data columns (no header)**—ideal for appending rows into an existing table.
* **`Copy as Multi-Line List`:** Ready to paste as bullet points into PowerPoint slide text boxes.
* **`Copy as Markdown Table` / JSON:** Great for Notion, GitHub, and electronic lab notebooks (inside **`Detailed Molecule Info Window...`**, choose a format from the bottom dropdown and click **`Copy All`**, or double-click any individual property row to copy it).

## 3. Privacy, Updates & Compatibility

### Q. Are my chemical structures sent to external servers?
**No — `func_SMILES2IMG` ships Offline-by-Default (`Online Lookup: OFF`).** All RDKit `2026.09.3` descriptor/SMARTS/InChI calculations, 2D Indigo rendering, Ketcher sketching, the built-in 115-compound catalog, local 30-day cache, and local Mol\* `.pdb`/`.cif` files run 100% locally with zero network requests (enforced down to a Chromium WebView2 `403` firewall). External PubChem, RCSB/AlphaFold, and GitHub update checks only run when you explicitly turn **`[SMILES]` ➔ `[Online Lookup]`** `ON` for the active file—and enterprises can lock it `OFF` permanently via `SMILES2IMG_OFFLINE=1` or GPO (`OfflineOnly=1`) ([setup guide](/guide/enterprise-policy)). See [Local-First Privacy & Offline-by-Default](/guide/#privacy) for details.

### Q. Is `Online Lookup` saved per file or globally across my PC?
**Per file (stored inside each document's OOXML `CustomXMLParts`)** across Excel (`.xlsx`), Word (`.docx`), and PowerPoint (`.pptx`):
* Every brand-new or untagged file defaults to **`OFF`**—even if another `ON` file is open at the same time (Excel workbooks are strictly isolated per workbook).
* When you toggle **`[SMILES]` ➔ `[Online Lookup]`** `ON` and save, the preference travels with that file to any PC; toggling back `OFF` removes the XML part cleanly.
* Whenever you open a file saved with `Online Lookup: ON`, a non-blocking **`func_SMILES2IMG`** floating toast immediately alerts you so you do not unknowingly enter proprietary structures. *(Enterprise locks `SMILES2IMG_OFFLINE=1` / GPO always override any file's `ON` state.)*
* Granular per-service checkboxes (`PubChem`, `Mol* remote fetch`, `Update check`) in **`About func_SMILES2IMG` ➔ `Network & Privacy`** are saved per user in `%LOCALAPPDATA%\Smiles2Img\settings.json`.

### Q. Should I use `=SMILES2IMG` or `=SMILES2IMG.FLOAT`?
* **Microsoft 365 / Excel 2024+:** Use `=SMILES2IMG(A2)` for true native in-cell pictures that sort and filter with table rows.
* **Excel 2016 / 2019 / 2021:** Append `.FLOAT` (`=SMILES2IMG.FLOAT(A2)`) to create cell-anchored floating shapes (`xlMoveAndSize`).

### Q. How do I check for updates or upgrade?
Enable **`[SMILES]` ➔ `[Online Lookup]`** (if currently `OFF`), open **`[SMILES]` ➔ `[About func_SMILES2IMG]`**, and press **`[Check for Updates]`**—or re-run the [PowerShell Install](/guide/install) command anytime to upgrade to the latest release:

<FeatureMedia id="common-about-dialog" />

## Related Guides

- [**Installation & Setup**](/guide/install) — One-line PowerShell installer, offline manual ZIP setup, and update/uninstall commands.
- [**All 33 Excel Functions**](/excel/formulas) — Full parameter catalog, return data types, and shared styling tokens.
