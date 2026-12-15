# Names, Solvents, CAS Images

Resolve **English chemical names**, **common lab solvent acronyms** (`THF`, `DMF`, `DMSO`, `DCM`), **reagents**, or **CAS Registry Numbers** (`"50-78-2"`) via **`=NAME2SMILES`**, **`=CAS2SMILES`**, **`=CAS2NAME`**, **`=NAME2CAS`**, and **`=SMILES2CAS`**—and bridge cleanly into **`=SMILES2IMG(NAME2SMILES(A2))`** or **`=SMILES2IMG(CAS2SMILES(A2))`**—combining a built-in 115-compound offline catalog with a 30-day local PubChem cache.

<FormulaTable
  title="Name, CAS, Solvent Sheet"
  :columns='["Name / CAS", "Formula"]'
  :rows='[
    { input: "Aspirin", formula: "=SMILES2IMG(NAME2SMILES(A2))", desc: "Bridge common English drug/reagent name into SMILES2IMG", out: "2D Aspirin" },
    { input: "50-78-2", formula: "=SMILES2IMG(CAS2SMILES(A3))", desc: "Strict CAS Registry Number bridge (local checksum) into SMILES2IMG", out: "2D Aspirin" },
    { input: "", formula: "=CAS2NAME(\"50-78-2\")", desc: "Strict CAS Registry Number directly to substance name", out: "Aspirin" },
    { input: "", formula: "=NAME2CAS(\"THF\")", desc: "Solvent acronym or name directly to CAS Registry Number", out: "109-99-9" }
  ]'
/>

<FeatureMedia id="excel-name-cas" />

## 1. Built-In Offline Dictionary + Opt-In PubChem Cache (`Online Lookup`)

`=NAME2SMILES(name)`, `=CAS2SMILES(cas)`, `=CAS2NAME(cas)`, `=NAME2CAS(name)`, and `=SMILES2CAS(smiles)`—used standalone or nested inside `=SMILES2IMG(NAME2SMILES(A2), ...)` / `=SMILES2IMG(CAS2SMILES(A2), ...)` (and `=SMILES2IMG.FLOAT` on Excel 2016–2021)—check the **built-in 115-compound offline catalog** and any **30-day local disk cache** (`%LOCALAPPDATA%\Smiles2Img`) first, so common drugs, solvents, amino acids, and CAS numbers resolve and render **100% offline** with zero network traffic.

::: info Offline-by-Default (`Online Lookup: OFF`), Per-Workbook Storage & Automatic `#N/A` Recalculation
To protect proprietary research, **`[SMILES]` ➔ `[Online Lookup]` defaults to `OFF`** for every new or untagged workbook:
* Any compound outside the built-in catalog/cache returns **`#N/A`** without sending requests (accompanied by a single non-intrusive `func_SMILES2IMG` toast and a `Diagnostics Log` entry).
* Click **`[SMILES]` ➔ `[Online Lookup]`** to turn it **`ON`** for the active workbook (`Workbook.CustomXMLParts`): `func_SMILES2IMG` clears negative caches and **automatically recalculates `#N/A` name/CAS lookup cells** (`=NAME2SMILES`, `=SMILES2NAME`, `=CAS2SMILES`, `=SMILES2CAS`, `=CAS2NAME`, `=NAME2CAS`, including composed `=SMILES2IMG(...)`) in that workbook—while keeping other open `OFF` workbooks strictly isolated—using built-in **4 req/s throttling** and **`503`/`429` retry backoff**, caching resolved entries locally for **30 days**. Opening a workbook saved with `ON` shows a non-blocking `func_SMILES2IMG` toast notice.
* Numeric CAS strings always validate check digits locally—`CAS2SMILES` and `CAS2NAME` return `#VALUE!` immediately on invalid format/check digits (such as `"50-78-3"`), while `NAME2SMILES` and `NAME2CAS` return `#N/A` without a network request.
:::

| Category | Built-In Offline Entries (Examples) | Excel Formula Example |
| :--- | :--- | :--- |
| **Lab Solvents** | `THF` (`109-99-9`), `DMSO` (`67-68-5`), `DMF` (`68-12-2`), `DCM` (`75-09-2`), `Acetonitrile` (`75-05-8`), `Ethyl Acetate` (`141-78-6`), `Acetone`, `Ethanol`, `Methanol`, `Pyridine`, `Toluene`, `Benzene`, `Chloroform`, `Diethyl Ether`, `Hexane`, `Cyclohexane` | `=SMILES2IMG(NAME2SMILES("THF"))` |
| **Extended Reagents *(PubChem ➔ 30-day cache)*** | `HATU`, `DIPEA`, `DMAP`, `EDCI`, `HOBt`, `mCPBA`, `TFA` *(cached locally 30 days after first lookup)* | `=SMILES2IMG(NAME2SMILES("HATU"))` |
| **Pharmaceuticals** | `Aspirin` (`50-78-2`), `Caffeine` (`58-08-2`), `Acetaminophen` (`Paracetamol`, `103-90-2`), `Ibuprofen` (`15687-27-1`), `Naproxen`, `Penicillin G`, `Amoxicillin`, `Artemisinin`, `Paclitaxel` | `=SMILES2IMG(CAS2SMILES("50-78-2"))` |
| **Biomolecules & Amino Acids** | `Glucose`, `Vitamin C`, `Citric Acid`, `Glycine`, `Alanine`, `Dopamine`, `Serotonin`, `Epinephrine`, `Cholesterol` | `=SMILES2IMG(NAME2SMILES("Caffeine"))` |

::: tip Works with Every Shared `[style]` & `[highlight]` Option
`=SMILES2IMG(NAME2SMILES(...))` uses the exact same `[style]` and `[highlight]` arguments and supports lossless `Style Presets` rewriting, `Copy SMILES`, `Copy Vector SVG`, and `Molecule Info`:
* ACS 1996 monochrome: `=SMILES2IMG(NAME2SMILES(A2), "preset=acs")`
* Dark Slide pastel CPK: `=SMILES2IMG(NAME2SMILES(A2), "preset=dark bg=#1E293B")`
* Highlighting carboxylic acids: `=SMILES2IMG(NAME2SMILES(A2), , "C(=O)[OH]")`

See [**Styles & Highlights**](/excel/styles-reactions) for the complete 13-key table.
:::

## 2. Recommended Pattern: Explicit `=NAME2SMILES` Column + `=SMILES2IMG` & Stoichiometry

In organic synthesis ELNs and reagent inventory sheets, resolve the chemical name or CAS number once in column `B` (`=NAME2SMILES(A2)`) so you can visually verify the resolved SMILES (salt/isomer) and feed column `B` into `=SMILES2IMG(B2)` and `=SMILES2MW(B2)` without duplicate lookups:

| Col A (Input Name / CAS) | Col B (`=NAME2SMILES(A2)`) | Col C (`=SMILES2IMG(B2)`) | Col D (`=SMILES2MW(B2)`) |
| :--- | :--- | :---: | :---: |
| `Salicylic Acid` | `O=C(O)c1ccccc1O` | *(2D structure)* | `138.12` |
| `50-78-2` *(Aspirin)* | `CC(=O)Oc1ccccc1C(=O)O` | *(2D structure)* | `180.16` |
| `DIPEA` *(PubChem ➔ 30d cache)* | `CCN(C(C)C)C(C)C` | *(2D structure)* | `129.24` |

## Related Guides

- [**SMILES, InChI**](/excel/structures) — Unified 3-argument architecture and multi-row SMILES/InChI tables
- [**Styles & Highlights**](/excel/styles-reactions) — Customize colors, ACS B&W, SMARTS highlighting, and rotation
- [**Identifier Conversion**](/excel/data-sdf) — Convert Names & CAS # to canonical SMILES (`=NAME2SMILES`) and `InChIKey` (`=SMILES2INCHIKEY`)
