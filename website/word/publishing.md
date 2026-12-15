# 4. Journal Finish, Vector SVG, Co-Author Sharing

Run this pre-submission checklist before exporting your Microsoft Word manuscript to PDF or uploading to ACS, RSC, Wiley, Elsevier, Nature, or patent portals.

<FeatureMedia id="word-ch6-publication-finish" />

## Pre-Submission Checklist

### Step 1: Unify Every 2D Structure & Scheme to ACS B&W (`Style Presets`)

When colored internal drafts need strict monochrome line art for journal submission:

1. **Choose Your Scope in Word:**
   * **Entire Manuscript (Inline + Floating):** Leave no picture selected—simply keep your text cursor anywhere in prose.
   * **Single Table or Figure Only:** Highlight the specific table rows or paragraphs you want to convert.
2. Click **`[SMILES]` ➔ `[Style Presets ∨]` ➔ `[ACS Journal (1996 B&W)]`** (or **`[ACS Journal (1996 Color)]`** for theses/color journals; click **`[Style Presets]`** top button / Right-Click ➔ **`Edit Style...`** to preview `Patent`, `Textbook`, `Exam / Full H`, custom bond weights, CIP stereolabels, or SMARTS highlights live).
   * `func_SMILES2IMG` re-renders every 2D molecule and `KET` reaction scheme with transparent backgrounds and crisp black line art while preserving exact image sizes, column widths, and `STYLE:`/`HL:` metadata across future Ketcher double-click edits (`Mol*` 3D protein figures are automatically skipped).
   * Need to revert to color for a thesis or color preprint later? Run **`[Style Presets ∨]` ➔ `[ACS Journal (1996 Color)]`** or **`[Standard Color]`** (see [Style & Export Reference](/editor/publishing) for all 9 quick presets and the live Style Editor).

### Step 2: Export Vector `SVG` for TOC Graphics & Multi-Panel Figures

Standard bitmaps pixelate when resized or edited inside **Adobe Illustrator**, **Inkscape**, or **CorelDRAW** for a **Table of Contents (TOC) / Graphical Abstract** or multi-panel `Figure 1A–C`:

1. Click any 2D structure or KET reaction scheme in your Word manuscript (or highlight a SMILES string in prose).
2. Select a structure, open the **Copy PNG** arrow on the **SMILES** ribbon, and choose **Copy Vector SVG**. The exported graphic preserves the style and highlights. Click **Copy PNG** for transparent PNG. For ChemDraw CDXML and Ketcher KET, open the **Copy SMILES** arrow. These commands are also under **Chemical Structure** on right-click.
3. Press <kbd>Ctrl</kbd> + <kbd>V</kbd> inside Illustrator, Inkscape, or modern Microsoft 365 documents—every bond path, wedge, and atom label pastes as editable vector paths.

### Step 3: Extract Supporting Information (SI) Identifiers Without Typos

* **Characterization & HRMS Blocks:** Select each new compound in your manuscript and click **`[Molecule Info]` ➔ `[Multi-Line List]`** to paste clean Hill Formula, Average MW, Monoisotopic Exact Mass (`Da`), LogP, TPSA, SMILES, InChI, and InChIKey lines straight into your Supporting Information.
* **Single Identifiers for Submission Forms:** Use **`[Copy SMILES ∨]`** (`Copy SMILES`, `Copy InChI`, `Copy InChIKey`) on the ribbon whenever journal portals ask for machine-readable compound strings.

### Step 4: Verify Co-Author, macOS & PDF Sharing

* **No Broken Images for Readers:** All 2D structures are embedded as standard high-DPI PNG images and 3D models as standard `.glb` objects. Co-authors on **macOS**, Windows PCs without `func_SMILES2IMG`, Word Online, and journal editorial PDF converters open and print the `.docx` identically.
* **Round-Trip Editing Survives Co-Author Reviews:** Because chemical tags remain stored in picture **Alt Text** and `CustomXMLParts`, your co-authors can edit surrounding text or track changes on Mac, and when you reopen the `.docx` on Windows, double-click editing still works.

::: tip Reuse Your Manuscript Schemes in PowerPoint
Preparing a group meeting or conference deck from your paper? Click any KET reaction scheme in Word, press **`[SMILES]` ➔ `[Copy SMILES ∨]` ➔ `[Copy KET (Ketcher)]`**, switch to PowerPoint, click **`[Paste Structure]`**, and run **`[Style Presets ∨]` ➔ `[Dark Slide (Pastel Color)]`** or **`[Dark Slide (Pure White)]`**—your entire synthesis scheme transforms cleanly onto your dark slides.
:::

## Related Guides

- [**2. SAR Tables & Experimental Properties**](/word/tables-properties) — Lock table column widths and populate 12 descriptors automatically
- [**Style & Export Reference**](/editor/publishing) — Complete breakdown of the live **Style Editor**, 9 quick `Style Presets`, and 5 `Molecule Info` clipboard formats
- [**Document Sharing Guide**](/guide/troubleshooting/document-sharing) — How `.docx`, `.pptx`, and `.xlsx` files behave across macOS and add-in-free PCs
