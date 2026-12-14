# Word Ribbon & Context Menus

Complete command reference for the Microsoft Word **`[SMILES]`** ribbon tab and the 5 right-click **`Chemical Structure`** context menus.

<FeatureMedia id="word-ribbon-tools" />

## 1. Top `[SMILES]` Ribbon Commands

| Ribbon Group | Button / Menu | What It Does in Word |
| :--- | :--- | :--- |
| **Insert Structure** | `Insert / Edit Structure` | Opens Ketcher 2D to insert at cursor (preloads highlighted chemical text if selected), or re-edits the selected 2D picture |
| | `3D Structure (Mol*)` | Opens Mol\* 3D to insert a `2D Picture` (`.png`) or interactive `3D Model (GLB)` (local `.pdb`/`.cif` offline; fetches highlighted PDB ID when `Online Lookup` is `ON`), or re-edits a selected 3D figure |
| | `Paste Structure` | Converts highlighted SMILES, InChI, CDXML, KET, or compound name/CAS in place (or clipboard when nothing is highlighted); offers a 1-click prompt to enable `Online Lookup` for unlisted names while offline |
| **Styles** | `Customize Style` + 3×3 Preset Grid | Large **`Customize Style`** button opens the live-preview **Style Editor** (also via Right-Click ➔ **`Edit Style...`**); the adjacent 3×3 icon grid applies all 9 quick presets (General/Publication, Patent/Education, Slides/Dark) in one click across your selection or **entire Word document** (`STYLE:`/`HL:` preserved across Ketcher edits; `Mol*` skipped) |
| **Structure Tools** | `Copy SMILES ∨` *(Split Button)* | Primary click copies canonical SMILES from the selected structure picture or highlighted chemical text; click **`∨`** for **`Copy InChI`** or **`Copy InChIKey`** |
| | `Copy SVG ∨` *(Split Button)* | Primary click copies **WYSIWYG vector SVG** honoring saved `STYLE:`/`HL:` metadata for TOC graphics, Illustrator, or Inkscape; click **`∨`** for **`Copy CDXML (ChemDraw)`** or **`Copy KET (Ketcher)`** |
| | `Molecule Info` | Copies individual properties, 12-column tables, multi-line SI lists, Markdown, or opens the instant local property dialog (with opt-in `[Lookup Name on PubChem]`) |
| **Network** | `Online Lookup` *(Toggle, default `OFF`)* | Enables or blocks external PubChem, Mol\* remote PDB/AlphaFold, and GitHub update requests **per document** (saved inside `Document.CustomXMLParts`; opening an `ON` document shows a `func_SMILES2IMG` toast notice; locked `OFF` under `SMILES2IMG_OFFLINE=1` or GPO — [setup](/guide/enterprise-policy)) |
| **About** | `Online Docs` | Opens the official Word documentation portal (`/word/`) in your web browser |
| | `About func_SMILES2IMG` | Displays installed version, embedded engine versions, open-source licenses, **`Network & Privacy`** granular settings + `[Clear Local PubChem Cache]`, and update check |

## 2. Right-Click Context Menus (5 Word Contexts)

Right-clicking an **inline picture** (`InlinePicture`), a **floating picture** (`Picture`), a **drawing/3D shape** (`Shape`), **body text** (`Text`), or **inside a table cell** (`Table`) displays the 3-tier **`Chemical Structure`** flyout menu:

![Microsoft Word 3-tier Chemical Structure context menu](/images/word-context-menu-guide.png)

## Related Guides

- [**Double-Click & Editing Troubleshooting**](/word/troubleshooting/double-click) — Restore double-click editing and check Alt Text tags on shared `.docx` files
- [**Table Clipping & Style Presets Troubleshooting**](/word/troubleshooting/table-layout) — Fix top-clipped inline structures, table column shifts, and selection scopes
- [**1. 2D Structures & Reaction Schemes**](/word/structures) · [**2. SAR Tables & Experimental Properties**](/word/tables-properties) — Input modes and layout-safe compound tables
- [**Missing Ribbon Tab**](/guide/troubleshooting/ribbon-tab) — Re-enable disabled COM add-ins in Word
