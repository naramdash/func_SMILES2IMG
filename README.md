# func_SMILES2IMG — Chemical Structures & 3D Proteins inside Excel, Word & PowerPoint

[![Platform](https://img.shields.io/badge/Platform-Windows%20Office%20(Excel%20%7C%20Word%20%7C%20PowerPoint)-blue.svg)](https://naramdash.github.io/func_SMILES2IMG/guide/)
[![License](https://img.shields.io/badge/License-MIT-success.svg)](LICENSE)
[![Docs EN](https://img.shields.io/badge/Docs-English%20Guide-informational.svg)](https://naramdash.github.io/func_SMILES2IMG/)
[![Docs KO](https://img.shields.io/badge/문서-🇰🇷%20한국어%20가이드-0f766e.svg)](https://naramdash.github.io/func_SMILES2IMG/ko/)
[![Framework](https://img.shields.io/badge/.NET%20Framework-4.8-512BD4.svg)](https://dotnet.microsoft.com/)
[![Excel-DNA](https://img.shields.io/badge/Excel--DNA-1.9.0-green.svg)](https://excel-dna.net/)
[![RDKit](https://img.shields.io/badge/RDKit%20(Clang)-2026.09.3-38BDF8.svg)](https://www.rdkit.org/)
[![EPAM Indigo](https://img.shields.io/badge/EPAM%20Indigo-1.49.0-orange.svg)](https://lifescience.opensource.epam.com/indigo/)
[![EPAM Ketcher](https://img.shields.io/badge/EPAM%20Ketcher-v3.21.0-blueviolet.svg)](https://lifescience.opensource.epam.com/ketcher/)
[![Mol* Viewer](https://img.shields.io/badge/Mol*--Viewer-v5.13.1-teal.svg)](https://molstar.org/)

> Type a compound name or SMILES to render 2D chemical structures, molecular weights, LogP/TPSA, and 3D complexity metrics across Excel rows. Double-click any cell or picture to sketch in 2D with embedded EPAM Ketcher, or rotate 3D proteins with Mol\* — **free, open-source, and local-first (no admin rights required).**

<p align="center">
  <img src="website/public/hero-demo.webp" alt="func_SMILES2IMG Demo — Auto-render in Excel and double-click to edit in Ketcher 2D" width="820" />
</p>

---

## 📖 User Documentation

* 🇰🇷 **[한국어 공식 가이드 및 빠른 시작](https://naramdash.github.io/func_SMILES2IMG/ko/)**
* 🇺🇸 **[English Documentation & Quickstart](https://naramdash.github.io/func_SMILES2IMG/)**
* 📊 **[📥 Download Self-Contained Excel Playbook (.xlsx)](https://raw.githubusercontent.com/naramdash/func_SMILES2IMG/main/examples/func_SMILES2IMG_Excel_Playbook.xlsx)** — 10-tab interactive workbook with live formulas, physicochemical & 3D complexity KPIs, SMARTS dictionary, stoichiometry & hit-to-lead workflows, Reaction SMILES, `.FLOAT`, and all 22 strict functions.
* 📝 **[📥 Download Self-Contained Word Playbook (.docx)](https://raw.githubusercontent.com/naramdash/func_SMILES2IMG/main/examples/func_SMILES2IMG_Word_Playbook.docx)** — 6-page hands-on manuscript with double-click-editable structures, journal SAR table, KET synthesis schemes, Mol\* 3D `1CRN` figure, and ACS B&W exercise.
* 🎨 **[📥 Download Self-Contained PowerPoint Playbook (.pptx)](https://raw.githubusercontent.com/naramdash/func_SMILES2IMG/main/examples/func_SMILES2IMG_PowerPoint_Playbook.pptx)** — 8-slide dark-mode interactive deck with TextBox conversion lab, 4-card screening grid, KET mechanism slide, Mol\* 3D target, Q&A `Molecule Info`, and speaker notes.

---

## ⚡ Quick Install (Excel · Word · PowerPoint)

Open **PowerShell** and run this single command to automatically install, configure security, and register the add-in across Microsoft Office (Excel, Word, PowerPoint):

```powershell
# Latest stable release (v1.9.1)
irm https://raw.githubusercontent.com/naramdash/func_SMILES2IMG/main/install.ps1 | iex

# Latest preview release (v2.0.0-preview.4 — Native Clang RDKit 2026.09.3 engine + Offline-by-Default)
$v='v2.0.0-preview.4'; irm https://raw.githubusercontent.com/naramdash/func_SMILES2IMG/dev/install.ps1 | iex
```

> **What the installer automates:**  
> 1. Detects your Office bitness (32-bit vs. 64-bit) and installed Office applications (Excel, Word, PowerPoint)  
> 2. Downloads and places `func_SMILES2IMG` (Excel XLL, Word COM DLL, PowerPoint COM DLL) in `%APPDATA%\Microsoft\AddIns\Smiles2Img`  
> 3. Unblocks files (`Unblock-File`) to remove Windows security flags automatically  
> 4. Registers Excel, Word, and PowerPoint add-ins in HKCU registry (no admin rights required, loads automatically on start)  
> 💡 **Future Updates:** Running this exact command again in the future automatically upgrades to the latest release!  
> 🗑️ **Uninstallation:** Run `irm https://raw.githubusercontent.com/naramdash/func_SMILES2IMG/main/uninstall.ps1 | iex` anytime to cleanly remove all files and registry entries.

---

## ✨ Key Features

* ⚡ **Real-Time In-Cell Chemical Rendering:** `=SMILES2IMG(A2)` (molecules & `>>` reactions, plus `=SMILES2IMG.FLOAT` on Excel 2016–2021) renders native cell pictures in Microsoft Excel that scale with row/column sizing and recalculate dynamically, with 13 orthogonal `key=value` style keys (`preset=acs|acs-color|wiley|patent|textbook|expanded|slide|dark|dark-mono`, `theme=`, `bg=`, `ink=`, `hl-color=`, `weight=`, `size=`, `spacing=`, `margin=`, `carbon=`, `label=` with CIP *(R)/(S)* & *(E)/(Z)*, `rot=`, `align=`) and a dedicated 3rd `[highlight]` SMARTS argument (`=SMILES2IMG(A2, , "c1ccccc1")`). External Name, CAS Registry Number, and IUPAC InChI columns bridge cleanly via `=SMILES2IMG(NAME2SMILES(A2))`, `=SMILES2IMG(CAS2SMILES(A2))`, and `=SMILES2IMG(INCHI2SMILES(A2))`.
* 🔬 **Comprehensive Offline Cheminformatics (Native Clang RDKit `2026.09.3` — 22 Strict Excel UDFs):** Direct cell formulas `=SMILES2IMG`, `=SMILES2IMG.FLOAT`, `=SMILES2NAME`, `=NAME2SMILES`, `=CAS2SMILES`, `=SMILES2CAS`, `=CAS2NAME`, `=NAME2CAS`, `=INCHI2SMILES`, `=INCHI2INCHIKEY`, `=SMILES2MW`, `=SMILES2EXACTMASS`, `=SMILES2FORMULA`, `=SMILES2INCHI`, `=SMILES2INCHIKEY`, `=SMILES2LOGP`, `=SMILES2TPSA`, `=SMILES2HEAVY`, `=SMILES2RINGS`, `=SMILES2AROMATIC`, `=SMILES2FSP3`, and `=SMILES.MATCH` (stereochemistry-aware *R/S* & *E/Z* SMARTS, IUPAC InChI `1.07.3`, bit-for-bit parity with official Python RDKit).
* 🎨 **Live-Preview Style Editor, 9 Quick Presets, WYSIWYG Vector SVG & Native ChemDraw Two-Way Clipboard:** Click **`Customize Style`** (or right-click → **`Edit Style...`**) across Excel, Word, and PowerPoint to open the DPI-aware native WinForms **Style Editor** with real-time Indigo preview, a 3×3 grid of 9 presets (`Standard`, `ACS 1996`, `ACS Color`, `Patent`, `Textbook`, `Exam / Full H`, `Slide Bold`, `Dark Pastel`, `Dark White`, plus formula-compatible `preset=wiley`), two-way `key=value` editing, and SMARTS highlight tuning (`STYLE:`/`HL:` metadata preserved across Ketcher double-click edits and WYSIWYG `Copy SVG`). Copy canonical identifiers via **`Copy SMILES ∨` → `Copy InChI` / `Copy InChIKey`**, Substance Name, Formula, MW, or **`Copy SVG ∨` → `Copy CDXML (ChemDraw)` / `Copy KET`** — registering native binary **CDX** (`ChemDraw Interchange Format`) + **CDXML** + text so <kbd>Ctrl</kbd>+<kbd>V</kbd> pastes editable structures directly into ChemDraw Desktop, and <kbd>Ctrl</kbd>+<kbd>C</kbd> from ChemDraw pastes straight into Excel, Word, or PowerPoint via **`Paste Structure`**.
* ✏️ **Embedded Ketcher 2D Visual Sketcher & Excel Freeform 2D Picture (KET):** Offline molecular editor with warm WebView2 instance reuse supporting atoms, bonds, rings, charges, and multi-step reaction schemes. In Excel, click **`Insert / Edit In-cell`** for cell formulas (`=SMILES2IMG`) or **`Insert / Edit Float`** to insert/edit standalone `xlFreeFloating` KET reaction banners and R-group scaffolds (with automatic Yes/No fallback whenever non-SMILES elements like text annotations, R-groups, or multi-step arrows are drawn or pasted in cell mode).
* 🧬 **Embedded Mol\* 3D Macromolecular Viewer:** Visualize proteins, nucleic acids, and complexes directly across Excel, PowerPoint, and Word. Download PDB structures by ID, insert rotatable 3D GLB models or 2D publication images, and re-edit anytime with double-click.
* 🔄 **Lossless Document Persistence:** KET coordinates, chemical annotations, Mol* 3D session recipes (`.molj`), and per-file `Online Lookup` preferences are stored losslessly inside document XML metadata (`CustomXMLParts`) across Excel, Word, and PowerPoint, allowing seamless re-editing when sharing files with collaborators.
* 🛡️ **Offline-by-Default Per-File Privacy (`Online Lookup: OFF`):** Core physicochemical/SMARTS/InChI calculations (**native Clang RDKit `2026.09.3`**), 2D rendering (**EPAM Indigo `1.49.0`**), 2D sketching (**EPAM Ketcher**), the built-in 115-compound catalog, and local Mol\* `.pdb`/`.cif` files run 100% offline with a real-time Chromium WebView2 `403` firewall. Toggle **`[SMILES]` ➔ `[Online Lookup]`** `ON` per file (saved inside each document's OOXML `CustomXMLParts` across `.xlsx`/`.docx`/`.pptx`, with a `func_SMILES2IMG` open-file toast notice whenever an `ON` file is opened) for PubChem lookups (4 req/s throttling, `503`/`429` retry, and automatic Excel `#N/A` recalculation), RCSB/AlphaFold 3D fetch, or GitHub update checks—or lock it permanently offline via `SMILES2IMG_OFFLINE=1` / GPO (`OfflineOnly=1`) ([Enterprise Offline Lock guide](https://naramdash.github.io/func_SMILES2IMG/guide/enterprise-policy)).

---

## 🏗️ Architecture & Internal Lifecycle

```mermaid
sequenceDiagram
    autonumber
    actor User as Excel User
    participant F as Functions.cs
    participant C as CellImages.cs
    participant Cache as Hidden Cache Sheet (__SMILES2IMG)
    participant R as MoleculeRenderer (Indigo C++)
    participant U as CellImageUpdates.cs (Async Macro)

    User->>F: Enter formula =SMILES2IMG(A2, ...)
    F->>F: Parse arguments (key=value [style], SMARTS [highlight])
    F->>C: Query cell image reference
    C->>Cache: Lookup hash key via Excel MATCH
    alt Cache Hit
        Cache-->>F: Return existing cell ExcelReference (cached)
        F-->>User: Display cached image
    else Cache Miss
        C->>R: In-memory high-res PNG render
        R-->>C: Generated PNG byte stream
        C->>U: Enqueue async update & return temporary "" (blank)
        U->>Cache: Insert native in-cell picture into hidden sheet
        U->>F: Trigger worksheet recalculation
        F-->>User: Rendered molecule displayed in cell
    end
```

* **Local In-Memory Rendering:** Core structure rendering and property calculations execute locally in-process without external rendering servers or Node.js runtimes.
* **Cache Persistence & Workbook Portability:** Images are cached in an internal hidden sheet (`__SMILES2IMG`), allowing direct restoration when workbooks are saved and reopened.
* **Aspect-Ratio Preserving Shape Updates:** Word and PowerPoint add-ins replace structure images in-place without altering coordinates, table cell widths, or margins.

---

## 📂 Project Directory Structure

```text
func_SMILES2IMG/
├── office-addin/                       # Microsoft Office add-in workspace (.NET 4.8 + C++ RDKit bridge + Tests)
│   ├── Smiles2Img.sln                  # Visual Studio / .NET unified solution file
│   ├── Directory.Build.props           # Shared version, TFM (net48), compiler & dist/ staging config
│   ├── THIRD_PARTY_NOTICES.md          # Open-source license acknowledgments for Office add-in dependencies
│   ├── Smiles2Img.Core/                # Shared core engine (net48; folder-aligned namespaces)
│   │   ├── runtimes/                   # Statically linked (/MT, KERNEL32.dll only) win-x64 & win-x86 smiles2img_rdkit.dll
│   │   ├── assets/                     # Embedded offline web bundles (ketcher.zip, molstar.zip)
│   │   ├── Rendering/                  # NativeRdkit (RDKit 2026.09.3) & Indigo 1.49.0 (2D PNG/SVG/CDXML & KET bridge)
│   │   ├── Network/                    # NetworkPolicyManager (Offline-by-Default/GPO) & PubChemResolver
│   │   ├── Editors/                    # Ketcher v3.21.0 & Mol* v5.13.1 WebView2 forms, asset & session managers
│   │   ├── UI/                         # StyleEditorDialog, AboutDialog, MoleculeInfoDialog, RibbonXmlBuilder, DialogHelper, UiIcons, FloatingToast, MoleculeNotification
│   │   └── Office/                     # StructureMetadata, MoleculeActionHelper, StylePresets, SafeClipboard, SvgClipboardHelper, Com/
│   ├── Smiles2Img.Excel/               # Excel-DNA standalone XLL add-in (net48; Smiles2Img.Excel.*)
│   │   ├── AddIn.cs                    # Excel-DNA lifecycle & auto-open/close hooks
│   │   ├── Formulas/                   # ExcelFormulaRewriter.cs & Functions/{Rendering,Properties,Conversions,Search,_Common}/ (22 UDFs, 1-file-per-UDF)
│   │   ├── Images/                     # CellImages*, FloatingPictures*, ExcelCallerResolver.cs & NativeImageWorkbook.cs
│   │   ├── Editors/                    # ExcelStructureManager*.cs (5 partial files: cell formulas, Freeform 2D KET, Style Editor, Paste, Copy) & ExcelMolstarManager.cs
│   │   └── Ribbon/                     # SmilesRibbon.cs ([SMILES] tab & 3-tier context menu callbacks)
│   ├── Smiles2Img.Word/                # Word COM add-in DLL (net48; Smiles2Img.Word)
│   │   ├── WordAddIn.cs                # IDTExtensibility2 + IRibbonExtensibility + context menu callbacks
│   │   ├── WordStructureManager.cs     # 2D inline/floating structure images, Style Presets, quick paste & double-click
│   │   └── WordStructureManager.Molstar.cs # Partial class handling Word Mol* 3D models & CustomXMLParts persistence
│   ├── Smiles2Img.PowerPoint/          # PowerPoint COM add-in DLL (net48; Smiles2Img.PowerPoint)
│   │   ├── PowerPointAddIn.cs          # IDTExtensibility2 + IRibbonExtensibility + context menu + double-click hook
│   │   ├── PowerPointStructureManager.cs # 2D slide structure shape insertion, Style Presets, quick paste & metadata
│   │   └── PowerPointStructureManager.Molstar.cs # Partial class handling slide Mol* 3D models & persistence
│   ├── Smiles2Img.Tests/               # Categorized Unit, Strict, WebView2 UI & Live Office E2E suites (Unit/, E2E/, Scripts/)
│   ├── native/                         # LLVM clang-cl static C-ABI bridge for official RDKit 2026.09.3 + InChI 1.07.3
│   │   └── rdkit-bridge/               # smiles2img_rdkit.h / smiles2img_rdkit.cpp / CMakeLists.txt
│   └── dist/                           # Distribution output (ignored; x64/ & x86/ packed XLLs, DLLs & release ZIPs)
├── website/                            # VitePress documentation site (self-contained Node workspace)
│   ├── package.json & package-lock.json # VitePress dependencies, Playbook sync hooks & scripts
│   ├── .vitepress/                     # VitePress config, i18n routing & Vue components
│   ├── scripts/                        # sync-playbooks.js, audit-docs-links.js, audit-docs-media.js
│   ├── public/                         # Unified static media SSOT (/hero-demo.*, /images/*, /media/*, /examples/previews/*)
│   ├── guide/                          # English Guide (/guide/, /guide/faq)
│   ├── excel/                          # English Excel (/excel/, structures, properties, sar, formulas)
│   ├── word/ & powerpoint/ & editor/   # English Word, PowerPoint, and shared Editor (Ketcher, Mol*, publishing)
│   └── ko/                             # Korean mirror (ko/guide, ko/excel, ko/word, ko/powerpoint, ko/editor)
├── examples/                           # Single source of truth for self-contained Playbooks (.xlsx, .docx, .pptx)
├── scripts/                            # Build, Playbook & live media automation scripts
│   ├── build/                          # Package-Release.ps1, Build-RdkitNative.ps1
│   ├── playbooks/                      # Generate-All/Excel/Word/PowerPoint-Playbook.ps1, Generate-Playbook-Previews.ps1
│   └── media/                          # Capture-LiveDocsMedia.ps1, Capture-InteractiveMenus.ps1, Capture-InstallWalkthrough.ps1, LiveCaptureEngine.cs, Install-OfficeEnglishPack.ps1
├── .github/workflows/                  # GitHub Actions workflows (ci.yml, release.yml, deploy-docs.yml)
├── .editorconfig & .vscode/            # Enforces UTF-8 (no BOM) & CRLF across editors
├── install.ps1                         # Unified Office add-in installer (root preserved for raw URL compatibility)
├── uninstall.ps1                       # Unified Office add-in uninstaller (root preserved for raw URL compatibility)
├── AGENTS.md & .agents/                # Developer & AI agent guidelines (core rules + modular references)
├── FAR-FUTURE.md                       # Long-term architectural ideas
└── README.md                           # Main developer documentation (this file)
```

---

## 🛠️ Building & Distribution (For Developers)

### Prerequisites
* Windows 10 / 11
* [.NET SDK 8.0 or newer](https://dotnet.microsoft.com/) (targeting .NET Framework 4.8)
* [Node.js 18+ & npm](https://nodejs.org/) (for building the VitePress documentation)

### Full Solution Build Command
Run from the repository root:

```powershell
# Restore dependencies & build entire solution (packs Excel XLL and compiles Word/PowerPoint add-ins)
dotnet build office-addin/Smiles2Img.sln -c Release

# Generate release ZIP archives
powershell -ExecutionPolicy Bypass -File scripts\build\Package-Release.ps1
```

The resulting packed XLLs in `office-addin/dist/x64/` and `office-addin/dist/x86/` contain all dependencies (ExcelDna, IntelliSense, Clang-built RDKit `2026.09.3`, Indigo `1.49.0` 2D renderer) within a single self-extracting archive.

### Documentation Build Command
To develop or build the VitePress documentation locally:

```powershell
# Install documentation dependencies (first time)
npm --prefix website ci

# Start local development server with hot reload (auto-syncs Playbooks from examples/)
npm --prefix website run dev

# Build static documentation for production
npm --prefix website run build

# Preview production build locally
npm --prefix website run preview
```

---

## 🧪 Automated Testing & Verification

### 1. Category 1 Unit + Strict Tests (45 Suites) + Category 2 WebView2 / WinForms UI E2E (9 Suites)
Runs **54 test suites** (no Microsoft Office installation required; **4,828 strict unit cases**): verifies native Clang RDKit `2026.09.3` parity, stereo-aware *R/S* & *E/Z* SMARTS, 16-thread concurrency (`RdkitEngineUnitTests`), 13-key rendering & CIP *(R)/(S)* / *(E)/(Z)* + Dark Pastel CPK, 2D PNG/SVG/CDXML rendering & round-trip, strict 22-UDF Excel SMILES + Name/CAS/InChI bridge isolation & Ketcher non-SMILES canvas guard, transforms, molecule properties and complexity descriptors (`Formula`, `MW`, `Exact Mass`, `LogP`, `TPSA`, `Heavy Atoms`, `Rings`, `Aromatic Rings`, `Fsp3`), a 57-compound real-substance benchmark (`RealSubstanceEdgeCaseTests`), `NetworkPolicyManager` offline-by-default / per-file `CustomXMLParts` persistence & multi-document isolation / Env·GPO lock / 4 req/s PubChem throttling & `503`/`429` backoff / WebView2 `403` firewall (`NetworkPolicyUnitTests`), Excel/Word/PowerPoint Ribbon `<splitButton>` (`Copy SMILES ∨`, `Copy SVG ∨`, `Style Presets ∨`) / `<toggleButton>` & ContextMenu XML (`ValidateRibbonXml` + `VerifiedValidOfficeImageMsos`), lossless `ExcelFormulaRewriter` & `STYLE:`/`HL:` metadata persistence, `ThreadMouseDoubleClickHook` filtering, WinForms dialogs (`StyleEditorDialog` live preview worker, `MoleculeInfoDialog` Opt-In PubChem, `AboutDialog` 4 tabs incl. `Network & Privacy`, `func_SMILES2IMG`-branded `FloatingToast`), and live WebView2 Ketcher v3.21.0 + Mol\* v5.13.1 (offline `403` firewall + online `1CRN`) round-trip UI capture:

```powershell
dotnet run --project office-addin/Smiles2Img.Tests -c Release
```

The default Mol\* WebView2 suite loads a checked-in 1CRN fixture. Add `-- --live-network` to exercise the RCSB download in the same suite.

### 2. Full End-to-End Test Suite Including Live Office COM/XLL Automation (55 Suites)
Executes all 54 Unit & WebView2/WinForms UI suites plus live Microsoft **Word (COM)**, **PowerPoint (COM)**, and **Excel (Live `.xll` UDFs, Reaction SMILES, Style Presets + `StyleEditorDialog`, Per-File `CustomXMLParts` `Online Lookup` Persistence & Isolation, `OFF → ON` `#N/A` auto-recalculation & Modal UI popups)** automation:

```powershell
dotnet run --project office-addin/Smiles2Img.Tests -c Release -- --full

# Or run the live Office suite script directly after building:
powershell -NoProfile -STA -ExecutionPolicy Bypass -File office-addin/Smiles2Img.Tests/Scripts/Test-OfficeE2E.ps1
```

### 3. Additional Excel COM Automation Smoke & Stress Scripts
```powershell
# Standalone Excel lifecycle & cache restoration smoke tests
powershell -NoProfile -STA -ExecutionPolicy Bypass -File office-addin/Smiles2Img.Tests/Scripts/Excel-Smoke.ps1

# Live Excel 365 feature & full-option suite
powershell -NoProfile -STA -ExecutionPolicy Bypass -File office-addin/Smiles2Img.Tests/Scripts/Excel-365-FeatureTests.ps1

# 20-molecule bulk rendering & stress suite
powershell -NoProfile -STA -ExecutionPolicy Bypass -File office-addin/Smiles2Img.Tests/Scripts/Excel-DeepStressTests.ps1
```

### 4. Documentation Audits & Static Site Build
```powershell
node website/scripts/sync-playbooks.js
node website/scripts/audit-docs-links.js
node website/scripts/audit-docs-media.js
npm --prefix website run build
```

---

## 📄 License & Third-Party Notices

* Licensed under the [MIT License](LICENSE).
* See [office-addin/THIRD_PARTY_NOTICES.md](office-addin/THIRD_PARTY_NOTICES.md) for licenses and copyright notices of embedded third-party components (RDKit `2026.09.3` BSD-3-Clause, EPAM Indigo `1.49.0`, EPAM Ketcher `v3.21.0`, Mol\* `v5.13.1`, IUPAC InChI Toolkit `1.07.3`, Boost `1.87.0` headers, RingDecomposerLib `1.1.3`, Excel-DNA `1.9.0`, Microsoft Edge WebView2 `1.0.4370.26`).
