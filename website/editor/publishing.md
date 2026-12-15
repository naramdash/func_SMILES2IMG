---
prev:
  text: 3D Protein Viewer & GLB Models
  link: /editor/molstar
next:
  text: WebView2 Loading
  link: /editor/troubleshooting/webview2-loading
---

# Live Style Editor, Publication / Education / Dark Presets, Vector SVG & Property Tables

Customize chemical styles with real-time preview across Excel, Word, and PowerPoint, switch whole documents to **ACS 1996 B&W / Color**, **Patent Bold B&W**, **Textbook (All-C)**, **Exam / Expanded (Full H)**, **Presentation Bold**, or **Dark Slide** presets in one click, copy **WYSIWYG SVG vectors, ChemDraw CDXML, or Ketcher KET**, and export 12-column property tables.

## 1. 🎨 Live-Preview Style Editor & 9 Quick Presets (`Styles` Group)

When submitting a paper to a journal, formatting a thesis or grant figure, creating high-school/university chemistry exams and worksheets, preparing patent drawings, or switching a presentation to a dark theme, you never need to redraw molecules one by one. The dedicated **`[SMILES]` ➔ `Styles`** ribbon group (placed directly to the left of **`Structure Tools`** across Excel, Word, and PowerPoint) gives you 1-click access to everything:

* **Click the large `Customize Style` button** — or **Right-Click ➔ `Chemical Structure ➔ Edit Style...`** — to open the native WinForms **Style Editor** with a live EPAM Indigo preview, a 3×3 grid of 9 preset tiles (`Standard`, `ACS 1996`, `ACS Color`, `Patent`, `Textbook`, `Exam / Full H`, `Slide Bold`, `Dark Pastel`, `Dark White`; `preset=wiley` also stays fully supported in formulas), sliders for bond weight/spacing/size/margin/rotation, CIP stereolabels, **dual-mode highlight picker** (**`Exact Atoms (@)`** to click atoms/bonds, double-click rings, or drag/`Shift+drag`/`Alt+drag` only the exact spot you want, plus **`Pattern (SMARTS)`** & `Motifs ▾` for matching across compounds), and two-way `key=value` synchronization.
* **Click any tile in the 3×3 preset icon grid** directly beside `Customize Style` for instant 1-click presets organized in 3 columns (**Standard & ACS Journal**, **Patent & Education**, and **Slides & Dark Mode**) across your selection (or entire sheet/document/deck):

| `Styles` 3×3 Quick Preset | Visual Style & Specs | Best For | Equivalent Excel Formula |
| :--- | :--- | :--- | :--- |
| **🎨 `Standard Color`** | Transparent BG + IUPAC CPK (`weight=1.5`) | Everyday reports, spreadsheets & light slides | `=SMILES2IMG(A2)` |
| **✒️ `ACS Journal (1996 B&W)`** | Transparent BG + pure black (`weight=1.0`, `spacing=18`) | ACS, RSC, Nature & academic print manuscripts | `=SMILES2IMG(A2, "preset=acs")` |
| **🎨 `ACS Journal (1996 Color)`** | Transparent BG + ACS thin geometry (`weight=1.0`, `spacing=18`) + CPK heteroatom colors | Color journals, TOC / Graphical Abstracts, theses & grant proposals | `=SMILES2IMG(A2, "preset=acs-color")` |
| **⚖️ `Patent (Bold B&W)`** | Transparent BG + bold black (`weight=1.8`, `spacing=20`, `carbon=methyl`) | USPTO / EPO / KIPO patent filings & scanned proofs | `=SMILES2IMG(A2, "preset=patent")` |
| **📖 `Textbook (All-C Color)`** | Transparent BG + CPK color + all carbons (`carbon=all`, `weight=1.5`) | Classroom slides, general/introductory chemistry & biochemistry notes (`CH₃`/`CH₂`/`CH`) | `=SMILES2IMG(A2, "preset=textbook")` |
| **📝 `Exam / Expanded (Full H B&W)`** | Transparent BG + photocopy-crisp B&W (`weight=1.4`, `carbon=all`, explicit `-H` bonds) | High-school & general chemistry exams, worksheets & covalent-bonding exercises | `=SMILES2IMG(A2, "preset=expanded")` |
| **📊 `Presentation (Bold Color)`** | Transparent BG + bold CPK (`weight=2.0`) | Bright lecture slides & conference posters | `=SMILES2IMG(A2, "preset=slide")` |
| **🌙 `Dark Slide (Pastel Color)`** | Transparent BG + high-contrast pastel CPK + white carbon (`weight=2.0`) | Modern dark-themed slides (`#0F172A` / `#1E293B`) | `=SMILES2IMG(A2, "preset=dark")` |
| **⬜ `Dark Slide (Pure White)`** | Transparent BG + pure white monochrome (`weight=2.0`) | Dark slides, chalkboards & low-contrast projectors | `=SMILES2IMG(A2, "preset=dark-mono")` |
| **⚙️ `Customize Style... (Preview)`** | Opens the live-preview **Style Editor** (plus `preset=wiley`, custom `bg=`, `ink=`, `label=`, `rot=`, `align=`, `[highlight]`) | Fine-tuned journal figures & interactive style editing | Any 13-key `[style]` + `[highlight]` |

### How Scope & Metadata Persistence Work in Each App
* **📗 Excel:** Updates the 2nd `[style]` argument (and optionally 3rd `[highlight]` in the Style Editor) across your selected formula cells—or across the **entire active worksheet**—losslessly preserving per-cell `label=`, `rot=`, `align=`, dynamic expressions, and `[highlight]`.
* **📘 Word:** Re-renders structures in your selection—or across the **entire Word document**—and persists `STYLE:` / `HL:` metadata alongside `SMILES:` so double-clicking to edit in Ketcher keeps your applied preset and highlight automatically.
* **📙 PowerPoint:** Re-renders selected slide shapes—or every 2D chemical structure across the **entire presentation**—storing `STYLE` / `HL` in both `Shape.Tags` and `Title` so edits in Ketcher preserve your slide theme.

<FeatureMedia id="word-ch6-publication-finish" />

## 2. Copy Transparent PNG, Vector SVG, CDXML and KET

Standard screenshots (PNG/JPG bitmaps) blur or pixelate when zoomed in on large conference posters or high-DPI journal proofs.  
Select a structure, open the **Copy PNG** arrow on the **SMILES** ribbon, and choose **Copy Vector SVG**. The exported graphic preserves the style and highlights. Click **Copy PNG** for transparent PNG. For ChemDraw CDXML and Ketcher KET, open the **Copy SMILES** arrow. These commands are also under **Chemical Structure** on right-click.

| Target Format & Application | How It Works & Why It's Better |
| :--- | :--- |
| **Adobe Illustrator / Inkscape (`Copy Vector SVG`)** | Press <kbd>Ctrl</kbd> + <kbd>V</kbd> to paste editable vector paths and atom labels directly onto your artboard—customize bond thickness, colors, or layout freely. |
| **Conference Posters & Web (`Copy Vector SVG`)** | Scale structures up to A0 print sizes without pixelation, or paste raw `<svg>...</svg>` XML straight into VS Code / HTML. |
| **Office slides and documents (`Copy Image (PNG)`)** | Copies a transparent PNG with the selected style and highlights. A PowerPoint slide keeps its own background. Legacy bitmap consumers use an opaque white fallback, or dark slate with either Dark Slide preset. |
| **ChemDraw (`Copy SMILES ∨ ➔ Copy CDXML`)** | Registers native binary **CDX** (`ChemDraw Interchange Format`), UTF-8 **CDXML**, optional **MDLCT**, and plain `<CDXML>` text on the Windows clipboard in one click—press <kbd>Ctrl</kbd> + <kbd>V</kbd> directly in ChemDraw Desktop for an editable structure (or paste `<CDXML>` text into code editors). Works in reverse too: press <kbd>Ctrl</kbd> + <kbd>C</kbd> in ChemDraw and click **`Paste Structure`** in Excel, Word, or PowerPoint. |
| **Word / PowerPoint Canvas (`Copy SMILES ∨ ➔ Copy KET`)** | Copies lossless Ketcher JSON (`KET`) to move reaction schemes and exact 2D layouts between Word, PowerPoint, and Ketcher. |

<FeatureMedia id="powerpoint-slide-svg-animation" />

## 3. Molecule Info and Six Copy Formats

Click **Molecule Info** on the ribbon or choose **Chemical Structure → Molecule Info...** from the right-click menu. The dialog opens directly with per-row **Copy** buttons, a 2D preview menu, and a summary format selector.

<FeatureMedia id="common-molecule-info" />

### Key Calculated Properties at a Glance
1. **Substance Name:** Built-in 115-compound catalog & local 30-day cache resolve instantly offline (`Aspirin`); for unlisted compounds, `Molecule Info` never auto-uploads your SMILES—click the explicit **`[Lookup Name & CAS on PubChem]`** button inside the dialog (active when `[SMILES] ➔ [Online Lookup]` is `ON`) to query PubChem on demand.
2. **Chemical Formula:** Standard Hill notation (`C9H8O4`)
3. **Molecular Weight (MW):** Standard weight (`180.16 g/mol`)
4. **Monoisotopic Exact Mass:** High-resolution MS mass (`180.0423 Da`)
5. **LogP & TPSA:** Octanol/water partition (`1.31`) & polar surface area (`63.60 Å²`)
6. **Rings, Aromaticity & 3D Complexity:** Heavy Atoms (`13`), Total Rings (`1`), Aromatic Rings (`1`), and Fraction Csp3 (`Fsp3: 0.11`)
7. **Standard Identifiers:** Canonical SMILES, IUPAC InChI, and 27-character InChIKey
8. **CAS Number:** Copy the row or use **Copy SMILES → Copy CAS Number**. The built-in catalog and 30-day local cache work offline. Aspirin copies as `50-78-2`. If the number is missing locally, the copy command can query PubChem only when allowed for the current file. Reactions, query structures, and macromolecules are excluded from CAS lookup.

::: tip Reliable Guardrails for Queries & Unavailable Descriptors
For query / R-group (`*`, `[R1]`) structures, multi-component reaction schemes, or transition-metal / organometallic complexes whose Crippen LogP or Ertl TPSA cannot be parameterized, `Molecule Info` displays `—` (and leaves the corresponding column empty in 12-column TSV exports) rather than printing misleading `0.00` values.
:::

### 📋 6 Copy Formats Tailored to Where You're Pasting

Select a format at the bottom of **Molecule Info** and click **Copy All**. Multi-Line List, Markdown Table, JSON and Compact Summary include CAS when available. The two Excel formats use the existing 12 columns.

#### ① Start a New Table — 12-Column Header + Data Row (`Excel Table (With Header)`)
Copies a **2-row table (12 headers on Row 1 + 12 values on Row 2)** as both TSV text and a formatted HTML table. Paste into an empty Excel range or Word page to create a complete 12-column table in one step:
```text
Name	Formula	MW (g/mol)	Exact Mass	LogP	TPSA (Å²)	Heavy Atoms	Rings	Aromatic Rings	Fsp3	SMILES	InChIKey
Aspirin	C9H8O4	180.16	180.0423	1.31	63.6	13	1	1	0.11	CC(=O)Oc1ccccc1C(=O)O	BSYNRYMUTXBXSQ-UHFFFAOYSA-N
```

#### ② Append to an Existing Table — 12-Column Data Row Only (`Excel Row (TSV)`)
Copies **only the 12 tab-separated values without headers**. **Pressing <kbd>Ctrl</kbd> + <kbd>V</kbd> in the next empty row of an Excel sheet or Word/PowerPoint table automatically splits each property into its own adjacent cell!**
```text
Aspirin	C9H8O4	180.16	180.0423	1.31	63.6	13	1	1	0.11	CC(=O)Oc1ccccc1C(=O)O	BSYNRYMUTXBXSQ-UHFFFAOYSA-N
```

#### ③ PowerPoint Slides & Experimental Summaries (`Multi-Line List`)
Paste straight into any presentation text box or report for a clean multi-line summary:
```text
Substance Name: Aspirin
IUPAC Name: 2-acetyloxybenzoic acid
Formula: C9H8O4
Molecular Weight: 180.16 g/mol
Exact Mass: 180.0423
LogP: 1.31
TPSA: 63.6 Å²
Heavy Atoms: 13
Rings (Total / Aromatic): 1 / 1
Fraction Csp3 (Fsp3): 0.11
SMILES: CC(=O)Oc1ccccc1C(=O)O
InChI: InChI=1S/C9H8O4/c1-6(10)13-8-5-3-2-4-7(8)9(11)12/h2-5H,1H3,(H,11,12)
InChIKey: BSYNRYMUTXBXSQ-UHFFFAOYSA-N
```

#### ④ Notion · GitHub · Electronic Lab Notebooks (`Markdown Table`)
```markdown
| Property | Value |
| :--- | :--- |
| **Substance Name** | Aspirin |
| **IUPAC Name** | 2-acetyloxybenzoic acid |
| **Formula** | C9H8O4 |
| **Molecular Weight** | 180.16 g/mol |
| **Exact Mass** | 180.0423 |
| **LogP** | 1.31 |
| **TPSA** | 63.6 Å² |
| **Heavy Atoms** | 13 |
| **Rings (Total / Aromatic)** | 1 / 1 |
| **Fraction Csp3 (Fsp3)** | 0.11 |
| **SMILES** | `CC(=O)Oc1ccccc1C(=O)O` |
| **InChI** | `InChI=1S/C9H8O4/c1-6(10)13-8-5-3-2-4-7(8)9(11)12/h2-5H,1H3,(H,11,12)` |
| **InChIKey** | `BSYNRYMUTXBXSQ-UHFFFAOYSA-N` |
```

#### ⑤ Python & Data Pipelines (`Export as JSON`)
Inside the **Molecule Info dialog**, select **JSON** from the format dropdown at the bottom and click **`Copy All`** (or right-click any row ➔ **`Copy All (JSON)`**) to copy a structured JSON object containing all calculated descriptors:
```json
{
  "name": "Aspirin",
  "iupacName": "2-acetyloxybenzoic acid",
  "casNumber": "50-78-2",
  "formula": "C9H8O4",
  "molecularWeight": 180.16,
  "exactMass": 180.0423,
  "logP": 1.31,
  "tpsa": 63.6,
  "heavyAtomCount": 13,
  "ringCount": 1,
  "aromaticRingCount": 1,
  "fsp3": 0.11,
  "smiles": "CC(=O)Oc1ccccc1C(=O)O",
  "inchi": "InChI=1S/C9H8O4/c1-6(10)13-8-5-3-2-4-7(8)9(11)12/h2-5H,1H3,(H,11,12)",
  "inchiKey": "BSYNRYMUTXBXSQ-UHFFFAOYSA-N"
}
```

::: tip 6th Option in the Detailed Window: `Compact Summary`
The bottom format dropdown in **`Molecule Info`** also includes **`Compact Summary`**, which copies a single pipe-delimited line (`Name: Aspirin | Formula: C9H8O4 | MW: 180.16 g/mol | ...`) for inline notes, commit messages, or log entries.
:::

## 🚀 Continue Exploring

- [**All 22 Excel Functions**](/excel/formulas) — Complete parameter catalog, data types, and shared rendering options for all 22 chemical functions
- [**FAQ & Troubleshooting**](/guide/faq) — Quick answers for installation, Excel formulas, styling, SVG copy, and local-first privacy
