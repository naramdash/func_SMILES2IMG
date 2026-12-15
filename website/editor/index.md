---
prev:
  text: Getting Started
  link: /guide/getting-started
next:
  text: 3D Protein Viewer & GLB Models
  link: /editor/molstar
---

# Draw 2D Structures & Reaction Schemes (Ketcher)

Draw molecules and multi-step reaction schemes from scratch from the **`[SMILES]`** ribbon tab, or **double-click any existing structure** in Excel, Word, or PowerPoint to reopen and edit it in place.

<FeatureMedia id="common-ketcher-2d" />

::: tip 💡 Two-Way Round-Trip Editing Across Excel, Word & PowerPoint
* **Double-Click Re-Editing & In-Cell Parity:** Every structure inserted into an Excel cell, Word page, or PowerPoint slide reopens directly in Ketcher—**double-click** it anytime to edit with matching Kekulé aromatic bonds, horizontal layout, and synced canvas style (e.g., B&W for `preset=acs`, all-carbon labels for `preset=textbook`).
* **Top Toolbar, ChemDraw Keymap & Property Lookup:** Use **`Keymap: ChemDraw` / `Ketcher`** (defaults to ChemDraw shortcuts), **`?`** (offline shortcut cheat sheet), **`Background: White` / `Transparent`**, **`Cancel (Esc)`**, and **`Apply (Ctrl+Enter)`** in the top toolbar; inspect Formula, MW, and Exact Mass via Ketcher's **Calculated Values** tool or Office's **`[Molecule Info]`** menu.
* **Offline Execution:** Runs locally on your PC without internet access.
:::

## 1. Draw & Edit in 3 Steps

### Step 1. Open the Sketcher
* **Draw a New Structure:** Click **`[SMILES]`** ➔ **`[Insert / Edit In-cell]`** / **`[Insert / Edit Float]`** in Excel, or **`[Insert / Edit Structure]`** in Word & PowerPoint.
* **Edit an Existing Structure:** Simply **double-click** any chemical cell in Excel or structure picture in Word / PowerPoint.

### Step 2. Sketch Molecules or Reaction Schemes
* **Bonds & Ring Templates (Left Toolbar):** Place single, double, triple, or stereo bonds (wedges/hashes) and common ring templates (benzene, cyclohexane, cyclopentane).
* **Elements (Right Toolbar):** Pick common atoms (`C`, `N`, `O`, `S`, `P`, halogens) or open the full periodic table.
* **Multi-Step Reactions:** Use the reaction arrow (`➔`), plus sign (`+`), and text (`T`) tools to add catalysts (H₂SO₄), temperatures (55 °C), and reaction yields.

### Step 3. Choose Background & Apply (`Ctrl + Enter`)
* In the top bar, toggle between **`[Background: White]`** (for standard pages and sheets) and **`[Background: Transparent]`** (for dark slides and colored cells).
* Press <kbd>Ctrl</kbd> + <kbd>Enter</kbd> (or click **`Apply to Cell / Document / Slide`**) to insert the rendered structure straight into your document!

## 2. How Excel vs. Word & PowerPoint Save Your Drawing

<FeatureMedia id="excel-reactions-ket" />

Ketcher adapts automatically to the Office host so spreadsheets stay lightweight while manuscripts and slides stay lossless:

| Feature | Single Molecule or Simple `>>` Reaction | Multi-Step / Annotated Reaction Canvas (Text · Shapes · R-Groups · Multi-Arrows) |
| :--- | :--- | :--- |
| **Excel (`Insert / Edit In-cell` / `Insert / Edit Float`)** | **`Insert / Edit In-cell`** writes `=SMILES2IMG("...")` into empty cells, edits `=SMILES2IMG("...")` / editable `=SMILES2IMG(A2)` cells in place, keeps plain/`="..."` SMILES cells as strings, and warns/blocks on conversion or calculated formulas (`INCHI2SMILES`, `NAME2SMILES`, `CAS2SMILES`, etc.) | Prompts Yes/No to insert as a standalone **Freeform 2D Picture (KET)** (`xlFreeFloating`) without losing your drawing—or click **`Insert / Edit Float`** directly to insert/edit floating KET diagrams |
| **Word / PowerPoint Picture** | High-DPI image + embedded SMILES/KET metadata | High-DPI image + lossless embedded KET JSON metadata (preserves every arrow angle, catalyst label, and coordinate) |
| **Double-Click Re-Edit** | Restores the exact molecule or `>>` reaction | Restores every arrow angle, reagent label, and coordinate in Excel Freeform 2D Pictures, Word & PowerPoint |

## 3. Essential Actions & Editor Shortcuts (`Keymap: ChemDraw` Default)

The editor opens in **`Keymap: ChemDraw`** mode by default (toggle anytime in the top bar between **`ChemDraw`** and **`Ketcher`**, or press <kbd>?</kbd> for the built-in offline cheat sheet):

| Action / Shortcut | Mode | Description |
| :--- | :---: | :--- |
| **Ribbon `[Insert / Edit]` / Double-Click** | Both | Open Sketcher or reopen any existing molecule / reaction scheme in place |
| <kbd>Ctrl</kbd> + <kbd>Enter</kbd> / <kbd>Esc</kbd> | Both | Apply drawing to Excel/Word/PowerPoint (`Ctrl+Enter`) or close modal / cancel (`Esc`) |
| <kbd>Ctrl</kbd> + <kbd>Shift</kbd> + <kbd>K</kbd> | ChemDraw | Clean Up Structure (2D Layout; Ketcher mode: <kbd>Ctrl</kbd>+<kbd>L</kbd>) |
| <kbd>Space</kbd> | ChemDraw | Return to Selection tool or toggle Select All without closing the editor |
| <kbd>Enter</kbd> *(hover atom/bond)* | ChemDraw | Open Atom / Bond Properties dialog on the hovered item (Ketcher mode: <kbd>/</kbd>) |
| <kbd>Ctrl</kbd> + <kbd>Shift</kbd> + <kbd>F</kbd> / <kbd>V</kbd> | ChemDraw | Flip Horizontal / Vertical (Ketcher mode: <kbd>Alt</kbd>+<kbd>H</kbd>/<kbd>V</kbd>) |
| <kbd>Ctrl</kbd> + <kbd>Shift</kbd> + <kbd>X</kbd> / <kbd>Ctrl</kbd> + <kbd>Alt</kbd> + <kbd>C</kbd> | ChemDraw | Check Structure (`Ctrl+Shift+X`) or Copy SMILES (`Ctrl+Alt+C`) |
| <kbd>c</kbd> <kbd>n</kbd> <kbd>o</kbd> <kbd>s</kbd> <kbd>p</kbd> <kbd>f</kbd> <kbd>l</kbd>(Cl) <kbd>b</kbd>(Br) <kbd>i</kbd> | Both | Hover atom hotkeys; type `Boc`, `Ph`, `CF3`, `OAc` on canvas for instant Abbreviation Lookup |
| <kbd>1</kbd> / <kbd>2</kbd> / <kbd>3</kbd> / <kbd>4</kbd> & <kbd>?</kbd> | Both | Single (wedge/hash cycle), double, triple, aromatic bonds; press <kbd>?</kbd> for offline cheat sheet |

## 🚀 Continue Exploring

- [**Mol\* 3D Protein & Crystal Viewer**](/editor/molstar) — Load PDB structures (e.g., 1CRN, 6LU7) and capture 3D protein ribbons & binding pockets
- [**Publishing, SVG, Property Tables**](/editor/publishing) — Convert drawn molecules to ACS B&W or copy SVG via `[Copy PNG ∨]` and CDXML or KET via `[Copy SMILES ∨]`
