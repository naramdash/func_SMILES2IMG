# Introduction

**`func_SMILES2IMG`** brings live, editable 2D chemical structures, molecular descriptors, and 3D protein models directly into **Microsoft Excel, Word, and PowerPoint**.

Instead of copy-pasting static screenshots from external drawing tools, write simple formulas in Excel to render hundreds of rows at once, or insert structures in Word and PowerPoint that stay editable on double-click. Core rendering and property calculations run **locally on your PC**—free and open-source under the MIT license.

## What You Can Do Across Microsoft Office

| Office App | What You Can Do | Guide |
| :--- | :--- | :--- |
| <AppBadge app="excel" /> | Render SMILES—or bridged compound names, CAS numbers, and InChI—into live in-cell 2D structures (`=SMILES2IMG`), and run 22 property, 3D complexity, conversion, and SAR formulas across tables. | <span class="s2i-nowrap">[Overview →](/excel/)</span> |
| <AppBadge app="word" /> | Insert crisp inline structures into manuscripts and fixed-width SAR tables, copy descriptors cleanly via `Molecule Info`, switch the whole document to ACS B&W, and copy lossless Vector SVG / CDXML / KET. | <span class="s2i-nowrap">[Overview →](/word/)</span> |
| <AppBadge app="powerpoint" /> | Convert slide textboxes into transparent dark-mode structures, embed 360°-rotatable 3D proteins (`.glb`), and switch deck themes with `Style Presets`. | <span class="s2i-nowrap">[Overview →](/powerpoint/)</span> |

All three apps include the built-in offline **[Ketcher 2D](/editor/)** sketcher and **[Mol\* 3D](/editor/molstar)** macromolecular viewer—double-click any inserted structure or reaction scheme to re-edit it in place without disturbing your layout.

![func_SMILES2IMG running in Microsoft Excel](/images/excel-showcase.png)

![func_SMILES2IMG running in Microsoft Word](/images/word-showcase.png)

![func_SMILES2IMG running in Microsoft PowerPoint](/images/powerpoint-showcase.png)

## Why `func_SMILES2IMG`?

| Feature | **func_SMILES2IMG** | **ChemDraw / JChem for Office** | **Chem4Word** |
| :--- | :--- | :--- | :--- |
| **License & Cost** | **Free & Open-Source (MIT)** | Paid commercial subscription | Free & open-source |
| **Supported Office Apps** | **Excel + Word + PowerPoint** | Excel + Word + PowerPoint | Word only |
| **Excel Structure Cells** | **Native in-cell formulas (`=SMILES2IMG`)** & `.FLOAT` shapes (no sheet conversion needed) | Requires worksheet conversion or proprietary objects | N/A |
| **3D Macromolecules** | **Built-in Mol\* (rotatable `.glb` 3D models & 2D PNG)** | Requires separate 3D software | Not supported |
| **Installation Rights** | **No Admin rights needed** (per-user PowerShell setup) | Requires Admin installer & license activation | Requires setup wizard |

## Local-First Privacy, Offline-by-Default & Sharing {#privacy}

### Offline-by-Default Protection & `Online Lookup` Toggle
Core physicochemical/3D/SAR/InChI calculations (**native Clang RDKit `2026.09.3`**), 2D rendering (**EPAM Indigo `1.49.0`**), 2D sketching (**EPAM Ketcher**), the 3D viewer runtime (**Mol\***), the built-in 115-compound offline catalog, Style Presets, and SVG/CDXML/KET copy run **100% locally on your PC**.

To protect proprietary structures and intellectual property, **`[Online Lookup]` defaults to `OFF` (Offline Mode)** for every new or untagged Excel, Word, and PowerPoint file:
* **Zero Background Uploads:** While `Online Lookup` is `OFF` for the active file, all external network requests are blocked—including a real-time Chromium WebView2 `403` firewall inside Mol\* and Ketcher.
* **Explicit lookup from Molecule Info:** Opening the dialog shows local descriptors and names or CAS numbers from the built-in catalog and 30-day cache. Use **Lookup Name & CAS on PubChem** for missing values when `Online Lookup` is enabled for the file. **Copy CAS Number** also checks local data first and applies the same file policy.
* **Per-File Storage (`CustomXMLParts`) & Open-File Notice:** Click **`[SMILES]` ➔ `[Online Lookup]`** on the ribbon to toggle `ON`/`OFF` **for the active file**—the preference is saved inside the document's OOXML `CustomXMLParts` (uniformly across `.xlsx`, `.docx`, and `.pptx`) so it travels with the file while keeping other open or brand-new files strictly `OFF`. Whenever you open a file whose `CustomXMLParts` has `Online Lookup: ON`, a non-blocking **`func_SMILES2IMG`** floating toast alerts you immediately. Granular per-user service checkboxes and **`[Clear Local PubChem Cache]`** are available under **`About func_SMILES2IMG` ➔ `Network & Privacy`** to control these 3 optional online services:
  1. **PubChem Name / CAS & RCSB Metadata Lookup:** Resolves unlisted compound names/CAS (`=NAME2SMILES`, `=SMILES2NAME`, `=CAS2SMILES`, `=SMILES2CAS`, `=CAS2NAME`, `=NAME2CAS`, including composed `=SMILES2IMG(...)`) with automatic 4 req/s throttling, `503`/`429` retry backoff, and 30-day local disk caching. In Excel, switching `Online Lookup` from `OFF` to `ON` **automatically recalculates `#N/A` name/CAS lookup formula cells** in that workbook while keeping other open `OFF` workbooks strictly isolated.
  2. **Mol\* Remote 3D Fetch:** Downloads public crystal/AlphaFold structures by 4-letter PDB code (`1CRN`, `4HHB`, `6LU7`, etc.) from RCSB PDB / PDBe / AlphaFold *(local `.pdb`/`.cif`/`.sdf` files always open offline)*.
  3. **GitHub Update Check:** Clicking **`[Check for Updates]`** in `About` checks GitHub Releases.
* **Enterprise IT Hard Lock:** Organizations can permanently lock external lookups off (overriding any file's saved `ON` flag and disabling the ribbon toggle across all 3 Office apps) by setting environment variable **`SMILES2IMG_OFFLINE=1`** or Windows Group Policy registry **`HKLM\SOFTWARE\Policies\func_SMILES2IMG\OfflineOnly = 1`** (or `HKCU`) — see [**Enterprise Offline Lock**](/guide/enterprise-policy) for step-by-step environment variable, registry, GPO, and Intune setup, verification, and removal.

### Viewing Documents Without the Add-In (Mac & Colleagues)
* **Word (`.docx`) & PowerPoint (`.pptx`):** 2D structures are saved as standard high-DPI PNG images and 3D proteins as standard `.glb` 3D models—anyone on Windows, **macOS**, iPad, or Office for the Web can view, print, and export to PDF without installing the add-in.
* **Excel (`.xlsx`):** Cached images and calculated values remain visible on other PCs; before sharing a final sheet externally where recalculation (<kbd>F9</kbd>) may occur, paste formula columns as values or export to PDF.

## System Requirements

| Component | Requirement | Notes |
| :--- | :--- | :--- |
| **OS** | Windows 10 / Windows 11 | Supports both 32-bit and 64-bit systems |
| **Microsoft Office** | Office 2016 / 2019 / 2021 / 2024 / Microsoft 365 | Desktop installations |
| **Runtime** | .NET Framework 4.8 & Edge WebView2 | Pre-installed on Windows 10 & Windows 11 |

## Next Steps

- [**Installation**](/guide/install) — Install across Excel, Word, and PowerPoint with one PowerShell command—no admin rights required.
- [**Getting Started (First Molecule)**](/guide/getting-started) — Render your first structure in Excel, Word, or PowerPoint.
- [**Interactive Playbooks**](/guide/playbooks) — Download the self-contained Excel (10 tabs), Word (6 pages), and PowerPoint (8 slides) playbooks.
