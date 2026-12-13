---
prev:
  text: 3D Protein Viewer & GLB Models
  link: /editor/molstar
next:
  text: WebView2 Loading
  link: /editor/troubleshooting/webview2-loading
---

# Live Style Editor, Publication Presets (ACS / Patent / Dark), Vector SVG & Property Tables

Customize chemical styles with real-time preview across Excel, Word, and PowerPoint, switch whole documents to **ACS 1996 B&W**, **Patent Bold B&W**, **Presentation Bold**, or **Dark Slide** presets in one click, copy **WYSIWYG SVG vectors, ChemDraw CDXML, or Ketcher KET**, and export 12-column property tables.

## 1. 🎨 Live-Preview Style Editor & 6 Quick Presets (`Style Presets ∨`)

When submitting a paper to a print journal, preparing patent drawings, or switching a presentation to a dark theme, you never need to redraw molecules one by one. **`[SMILES]` ➔ `[Style Presets ∨]`** is a ribbon **split button** across Excel, Word, and PowerPoint:

* **Click the top button (`Style Presets`)** — or **Right-Click ➔ `Chemical Structure ➔ Edit Style...`** — to open the native WinForms **Style Editor** with a live EPAM Indigo preview, 7 preset tiles (`Standard`, `ACS 1996`, `Wiley`, `Patent`, `Slide Bold`, `Dark Pastel`, `Dark White`), sliders for bond weight/spacing/size/margin/rotation, CIP stereolabels, SMARTS highlight editor, and two-way `key=value` synchronization.
* **Click the `∨` dropdown arrow** for instant 1-click presets across your selection (or entire sheet/document/deck):

| `Style Presets ∨` Quick Preset | Visual Style & Specs | Best For | Equivalent Excel Formula |
| :--- | :--- | :--- | :--- |
| **🎨 `Standard Color`** | Transparent BG + IUPAC CPK (`weight=1.5`) | Everyday reports & light slides | `=SMILES2IMG(A2)` |
| **✒️ `ACS Journal (1996 B&W)`** | Transparent BG + pure black (`weight=1.0`, `spacing=18`) | ACS, RSC, Nature & academic manuscripts | `=SMILES2IMG(A2, "preset=acs")` |
| **⚖️ `Patent (Bold B&W)`** | Transparent BG + bold black (`weight=1.8`, `spacing=20`, `carbon=methyl`) | USPTO / EPO / KIPO patent filings & scanned proofs | `=SMILES2IMG(A2, "preset=patent")` |
| **📊 `Presentation (Bold Color)`** | Transparent BG + bold CPK (`weight=2.0`) | Bright lecture slides & conference posters | `=SMILES2IMG(A2, "preset=slide")` |
| **⬜ `Dark Slide (Pure White)`** | Transparent BG + pure white monochrome (`weight=2.0`) | Dark slides & low-contrast lecture projectors | `=SMILES2IMG(A2, "preset=dark-mono")` |
| **🌙 `Dark Slide (Pastel Color)`** | Transparent BG + high-contrast pastel CPK + white carbon (`weight=2.0`) | Modern dark-themed slides (`#0F172A` / `#1E293B`) | `=SMILES2IMG(A2, "preset=dark")` |
| **⚙️ `Customize Style... (Preview)`** | Opens the live-preview **Style Editor** (`Wiley`, custom `bg=`, `ink=`, `label=`, `rot=`, `align=`, `[highlight]`) | Fine-tuned journal figures & interactive style editing | Any 13-key `[style]` + `[highlight]` |

### How Scope & Metadata Persistence Work in Each App
* **📗 Excel:** Updates the 2nd `[style]` argument (and optionally 3rd `[highlight]` in the Style Editor) across your selected formula cells—or across the **entire active worksheet**—losslessly preserving per-cell `label=`, `rot=`, `align=`, dynamic expressions, and `[highlight]`.
* **📘 Word:** Re-renders structures in your selection—or across the **entire Word document**—and persists `STYLE:` / `HL:` metadata alongside `SMILES:` so double-clicking to edit in Ketcher keeps your applied preset and highlight automatically.
* **📙 PowerPoint:** Re-renders selected slide shapes—or every 2D chemical structure across the **entire presentation**—storing `STYLE` / `HL` in both `Shape.Tags` and `Title` so edits in Ketcher preserve your slide theme.

<FeatureMedia id="word-ch6-publication-finish" />

## 2. 🖼️ Copy WYSIWYG Vector SVG, ChemDraw CDXML & Ketcher KET (`Copy SVG ∨`)

Standard screenshots (PNG/JPG bitmaps) blur or pixelate when zoomed in on large conference posters or high-DPI journal proofs.  
Click the top face of **`[SMILES] ➔ [Copy SVG ∨]`** (or right-click ➔ **`Chemical Structure ➔ Copy Vector SVG`**) to copy a **WYSIWYG scalable vector graphic (`SVG`)** that reflects your cell's `[style]`/`[highlight]` (including referenced cells like `$D$1`) or your Word/PowerPoint shape's saved `STYLE:`/`HL:` metadata. Click the **`∨`** dropdown for **`Copy CDXML (ChemDraw)`** or **`Copy KET (Ketcher)`**:

| Target Format & Application | How It Works & Why It's Better |
| :--- | :--- |
| **Adobe Illustrator / Inkscape (`Copy SVG`)** | Press <kbd>Ctrl</kbd> + <kbd>V</kbd> to paste editable vector paths and atom labels directly onto your artboard—customize bond thickness, colors, or layout freely. |
| **Conference Posters & Web (`Copy SVG`)** | Scale structures up to A0 print sizes without pixelation, or paste raw `<svg>...</svg>` XML straight into VS Code / HTML. |
| **ChemDraw (`Copy SVG ∨ ➔ Copy CDXML`)** | Copies clean ChemDraw XML (`<CDXML>`) via embedded EPAM Indigo—and **`Paste Structure`** can also import CDXML back into Excel, Word, or PowerPoint. |
| **Word / PowerPoint Canvas (`Copy SVG ∨ ➔ Copy KET`)** | Copies lossless Ketcher JSON (`KET`) to move reaction schemes and exact 2D layouts between Word, PowerPoint, and Ketcher. |

<FeatureMedia id="powerpoint-slide-svg-animation" />

## 3. 🔬 Molecule Info Window & 5 Multi-Format Exports

**Right-click** any chemical cell or picture ➔ **`Chemical Structure ➔ Copy Molecule Info`** (or click **`[Molecule Info]`** on the ribbon) to inspect calculated properties and copy them in the format your document needs. Clicking **`Detailed Molecule Info Window...`** opens a standard Windows dialog with a 2D structure thumbnail preview, row **`Copy`** buttons, and a bottom format selector:

<FeatureMedia id="common-molecule-info" />

### Key Calculated Properties at a Glance
1. **Substance Name:** Built-in 115-compound catalog & local 30-day cache resolve instantly offline (`Aspirin`); for unlisted compounds, `Molecule Info` never auto-uploads your SMILES—click the explicit **`[Lookup Name on PubChem]`** button inside the dialog (active when `[SMILES] ➔ [Online Lookup]` is `ON`) to query PubChem on demand.
2. **Chemical Formula:** Standard Hill notation (`C9H8O4`)
3. **Molecular Weight (MW):** Standard weight (`180.16 g/mol`)
4. **Monoisotopic Exact Mass:** High-resolution MS mass (`180.0423 Da`)
5. **LogP & TPSA:** Octanol/water partition (`1.31`) & polar surface area (`63.60 Å²`)
6. **Rings, Aromaticity & 3D Complexity:** Heavy Atoms (`13`), Total Rings (`1`), Aromatic Rings (`1`), and Fraction Csp3 (`Fsp3: 0.11`)
7. **Standard Identifiers:** Canonical SMILES, IUPAC InChI, and 27-character InChIKey

::: tip Reliable Guardrails for Queries & Unavailable Descriptors
For query / R-group (`*`, `[R1]`) structures, multi-component reaction schemes, or transition-metal / organometallic complexes whose Crippen LogP or Ertl TPSA cannot be parameterized, `Molecule Info` displays `—` (and leaves the corresponding column empty in 12-column TSV exports) rather than printing misleading `0.00` values.
:::

### 📋 5 Copy Formats Tailored to Where You're Pasting

#### ① Start a New Table — 12-Column Header + Data Row (`Copy All Summary (Text)`)
Copies a **2-row table (12 headers on Row 1 + 12 values on Row 2)** as both TSV text and a formatted HTML table. Paste into an empty Excel range or Word page to create a complete 12-column table in one step:
```text
Name	Formula	MW (g/mol)	Exact Mass	LogP	TPSA (Å²)	Heavy Atoms	Rings	Aromatic Rings	Fsp3	SMILES	InChIKey
Aspirin	C9H8O4	180.16	180.0423	1.31	63.6	13	1	1	0.11	CC(=O)Oc1ccccc1C(=O)O	BSYNRYMUTXBXSQ-UHFFFAOYSA-N
```

#### ② Append to an Existing Table — 12-Column Data Row Only (`Copy as Excel Row (TSV Columns)`)
Copies **only the 12 tab-separated values without headers**. **Pressing <kbd>Ctrl</kbd> + <kbd>V</kbd> in the next empty row of an Excel sheet or Word/PowerPoint table automatically splits each property into its own adjacent cell!**
```text
Aspirin	C9H8O4	180.16	180.0423	1.31	63.6	13	1	1	0.11	CC(=O)Oc1ccccc1C(=O)O	BSYNRYMUTXBXSQ-UHFFFAOYSA-N
```

#### ③ PowerPoint Slides & Experimental Summaries (`Copy as Multi-Line List`)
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

#### ④ Notion · GitHub · Electronic Lab Notebooks (`Copy as Markdown Table`)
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
Inside the **Detailed Molecule Info Window**, select **JSON** from the format dropdown at the bottom and click **`Copy All`** (or right-click any row ➔ **`Copy All (JSON)`**) to copy a structured JSON object containing all calculated descriptors:
```json
{
  "name": "Aspirin",
  "iupacName": "2-acetyloxybenzoic acid",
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
The bottom format dropdown in **`Detailed Molecule Info Window...`** also includes **`Compact Summary`**, which copies a single pipe-delimited line (`Name: Aspirin | Formula: C9H8O4 | MW: 180.16 g/mol | ...`) for inline notes, commit messages, or log entries.
:::

## 🚀 Continue Exploring

- [**All 20 Excel Functions**](/excel/formulas) — Complete parameter catalog, data types, and shared rendering options for all 20 chemical functions
- [**FAQ & Troubleshooting**](/guide/faq) — Quick answers for installation, Excel formulas, styling, SVG copy, and local-first privacy
