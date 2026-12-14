# PowerPoint Ribbon & Context Menus

Complete command reference for the Microsoft PowerPoint **`[SMILES]`** ribbon tab and the 5 slide **`Chemical Structure`** right-click context menus.

<FeatureMedia id="powerpoint-slide-batch-style" />

## 1. Top `[SMILES]` Ribbon Commands

| Ribbon Group | Button / Menu | What It Does in PowerPoint |
| :--- | :--- | :--- |
| **Insert Structure** | `Insert / Edit Structure` | Opens Ketcher 2D to insert onto the active slide (preloads selected TextBox text if present), or re-edits a selected 2D shape |
| | `3D Structure (Mol*)` | Opens Mol\* 3D to insert a rotatable `3D Model (GLB)` or transparent `2D Picture` (local `.pdb`/`.cif` offline; fetches selected PDB ID when `Online Lookup` is `ON`), or re-edits a 3D shape |
| | `Paste Structure` | Converts a selected TextBox (`SMILES`, `InChI`, `CDXML`, `KET`, or compound name/CAS) in place, or pastes clipboard structure centered on slide (offers 1-click `Online Lookup` prompt for unlisted names while offline) |
| **Styles** | `Customize Style` + 3×3 Preset Grid | Large **`Customize Style`** button opens the live-preview **Style Editor** (also via Right-Click ➔ **`Edit Style...`**); the adjacent 3×3 icon grid applies all 9 quick presets (General/Publication, Patent/Education, Slides/Dark) in one click across selected shapes or every ungrouped 2D structure in the **entire presentation deck** (`Tags["STYLE"]`/`HL` persisted across Ketcher edits) |
| **Structure Tools** | `Copy SMILES ∨` *(Split Button)* | Primary click copies canonical SMILES from the selected shape or TextBox text; click **`∨`** for **`Copy InChI`** or **`Copy InChIKey`** |
| | `Copy SVG ∨` *(Split Button)* | Primary click copies **WYSIWYG vector SVG** honoring saved `Tags["STYLE"]`/`HL` metadata for A0 posters, Illustrator, or Inkscape; click **`∨`** for **`Copy CDXML (ChemDraw)`** or **`Copy KET (Ketcher)`** |
| | `Molecule Info` | Copies individual properties, multi-line speaker-note/card lists, 12-column tables, or opens the instant local property window (with opt-in `[Lookup Name on PubChem]`) |
| **Network** | `Online Lookup` *(Toggle, default `OFF`)* | Enables or blocks external PubChem, Mol\* remote PDB/AlphaFold, and GitHub update requests **per presentation** (saved inside `Presentation.CustomXMLParts`; opening an `ON` deck shows a `func_SMILES2IMG` toast notice; locked `OFF` under `SMILES2IMG_OFFLINE=1` or GPO — [setup](/guide/enterprise-policy)) |
| **About** | `Online Docs` | Opens the official PowerPoint documentation portal (`/powerpoint/`) in your web browser |
| | `About func_SMILES2IMG` | Displays installed version, embedded engine versions, open-source licenses, **`Network & Privacy`** granular settings + `[Clear Local PubChem Cache]`, and update check |

## 2. Right-Click Context Menus (5 Slide Contexts)

Right-clicking a **picture** (`ContextMenuPicture`), a **shape** (`ContextMenuShape`), **inside an editing TextBox** (`ContextMenuText`), or **a table** (`ContextMenuTable`) exposes the full 3-tier **`Chemical Structure`** menu; right-clicking an empty **slide canvas / frame** (`ContextMenuFrame`) shows quick insert commands (`Insert / Edit`, `3D Structure (Mol*)`, `Paste Structure`):

![PowerPoint 3-tier Chemical Structure context menu](/images/powerpoint-context-menu-guide.png)

## Related Guides

- [**Dark Slides & Grouped Shapes Troubleshooting**](/powerpoint/troubleshooting/dark-slides) — Fix white boxes, invisible dark lines, and grouped cards skipped by `Style Presets`
- [**3D Models & Double-Click Troubleshooting**](/powerpoint/troubleshooting/3d-editing) — Troubleshoot `.glb` rotation, file sizes, double-click editing, and podium PC sharing
- [**1. 2D Structures & Reaction Slides**](/powerpoint/slides-structures) · [**2. Dark Mode, Cards, Deck Restyle**](/powerpoint/dark-mode) — Slide conversion and theme workflows
- [**Offline PDB Files (Mol\*)**](/editor/troubleshooting/offline-pdb) — Load local `.pdb` / `.cif` models without network access
