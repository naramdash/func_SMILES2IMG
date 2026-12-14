# Identifier Conversions & `InChIKey` Deduplication

Standardize and deduplicate chemical identifiers across **Name**, **CAS Registry Number**, **Canonical SMILES**, **IUPAC InChI**, and **27-character `InChIKey` hashes**—enabling exact `XLOOKUP` joins and duplicate removal across merged vendor or literature tables.

<FormulaTable
  title="Identifier Conversion Sheet"
  :columns='["Input (Name / CAS / SMILES / InChI)", "Formula"]'
  :rows='[
    { input: "", formula: "=CAS2SMILES(\"50-78-2\")", desc: "Strict CAS Registry # (local checksum) to canonical SMILES", out: "CC(=O)Oc1ccccc1C(=O)O" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2CAS(A3)", desc: "Strict SMILES to representative CAS Registry #", out: "50-78-2" },
    { input: "", formula: "=CAS2NAME(\"50-78-2\")", desc: "Strict CAS Registry # directly to substance name", out: "Aspirin" },
    { input: "", formula: "=NAME2CAS(\"THF\")", desc: "Chemical name or solvent acronym directly to CAS #", out: "109-99-9" },
    { input: "CC(=O)Oc1ccccc1C(=O)O", formula: "=SMILES2INCHIKEY(A6)", desc: "Canonical 27-char InChIKey hash", out: "BSYNRYMUTXBXSQ-..." },
    { input: "InChI=1S/C2H6O/c1-2-3/h3H,2H2,1H3", formula: "=INCHI2SMILES(A7)", desc: "IUPAC InChI back to canonical SMILES", out: "CCO" }
  ]'
/>

<FeatureMedia id="excel-conversions" />

## 1. Cross-Notation Conversion Functions

Every identifier conversion returns a native Excel text `String` (structural conversions between SMILES, InChI, and InChIKey run **100% offline**; `NAME2SMILES`, `SMILES2NAME`, `CAS2SMILES`, `SMILES2CAS`, `CAS2NAME`, and `NAME2CAS` resolve the built-in 115-compound catalog + 30-day local cache offline, and query PubChem when **`[SMILES]` ➔ `[Online Lookup]`** is `ON`):

| Conversion Direction | Excel Formula | Example Output (`Aspirin`) |
| :--- | :--- | :--- |
| **Name or CAS # ➔ Canonical SMILES** | `=NAME2SMILES("Aspirin")` | `CC(=O)Oc1ccccc1C(=O)O` |
| **Strict CAS # ➔ Canonical SMILES** | `=CAS2SMILES("50-78-2")` | `CC(=O)Oc1ccccc1C(=O)O` |
| **Strict SMILES ➔ CAS #** | `=SMILES2CAS(A2)` | `50-78-2` |
| **Strict CAS # ➔ Name** | `=CAS2NAME("50-78-2")` | `Aspirin` |
| **Name / Alias ➔ CAS #** | `=NAME2CAS("Aspirin")` | `50-78-2` |
| **SMILES ➔ Name** | `=SMILES2NAME(A2)` | `Aspirin` |
| **SMILES ➔ IUPAC InChI** | `=SMILES2INCHI(A2)` | `InChI=1S/C9H8O4/c1-6(10)...` |
| **InChI ➔ Canonical SMILES** | `=INCHI2SMILES(A2)` | `CC(=O)Oc1ccccc1C(=O)O` |
| **SMILES ➔ InChIKey** | `=SMILES2INCHIKEY(A2)` | `BSYNRYMUTXBXSQ-UHFFFAOYSA-N` |
| **InChI ➔ InChIKey (Direct)** | `=INCHI2INCHIKEY(A2)` | `BSYNRYMUTXBXSQ-UHFFFAOYSA-N` |

::: info CAS Validation & Regulatory Caveat
* **Local Check-Digit Guard (`#VALUE!`):** `=CAS2SMILES` and `=CAS2NAME` validate the CAS format (`^\d{2,7}-\d{2}-\d$`) and mathematical check digit locally before any lookup—typos like `"50-78-3"` or non-CAS text immediately return `#VALUE!` with zero network traffic.
* **Reverse CAS Lookup (`=SMILES2CAS`, `=NAME2CAS`):** Built-in 115 compounds return curated CAS numbers offline. Unlisted compounds query PubChem `/synonyms/JSON` (when `Online Lookup: ON`) and return the highest-ranked valid CAS synonym. Because a molecule can have multiple historical, salt, or hydrate CAS numbers, always verify online CAS lookups against official SDS/regulatory records before filing.
:::

## 2. Deduplicating Multi-Vendor Tables with `InChIKey`

Different chemical suppliers and papers often serialize atom order differently in SMILES strings for the exact same molecule (e.g., `c1ccccc1C(=O)O` vs. `O=C(O)c1ccccc1`), making plain text matching miss duplicates.

Add a canonical helper column using `=SMILES2INCHIKEY(B2)`—because the 27-character `InChIKey` is an invariant hash independent of SMILES atom numbering:

| Task | Copy-Ready Excel Recipe (`D` = `=SMILES2INCHIKEY(B2)`) | Result |
| :--- | :--- | :--- |
| **Flag Duplicates Live** | `=IF(COUNTIF($D$2:$D$500, D2)>1, "Duplicate", "Unique")` | Highlights overlapping compounds automatically across sheets |
| **Exact Vendor Cross-Lookup** | `=XLOOKUP(D2, VendorB!$D:$D, VendorB!$E:$E, "Not Found")` | Joins assay data or pricing reliably even when SMILES strings differ |
| **Clean Master Table** | Select your table ➔ Excel **`[Data]` ➔ `[Remove Duplicates]`** on the `InChIKey` column | Removes chemically identical duplicate rows consistently |

## Related Guides

- [**Substructure Search**](/excel/sar) — Screen scaffolds with `=SMILES.MATCH` (`TRUE`/`FALSE`)
- [**All 22 Functions**](/excel/formulas) — Full parameter catalog across all 22 Excel functions
