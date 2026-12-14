# Formula Errors (`#NAME?`, `#VALUE!`, `#N/A`)

Diagnosis and fixes for every error or status code returned by `func_SMILES2IMG` formulas in Microsoft Excel.

## 1. `#NAME?` Error & Legacy Excel Notice

Excel displays `#NAME?` when it does not recognize the function name, or a `.FLOAT` guidance notice on perpetual Excel 2016–2021:

| Symptom | Cause | Fix |
| :--- | :--- | :--- |
| **`#NAME?` on every formula** | Add-in is not loaded/blocked, or workbook was recalculated on a PC without `func_SMILES2IMG` (`=SMILES2MW("CCO")` also returns `#NAME?`, or `[SMILES]` tab is missing). | Check [Installation Blocks](/guide/troubleshooting/install) and [Missing Ribbon Tab](/guide/troubleshooting/ribbon-tab). |
| **`"Needs Excel 2024/365: use SMILES2IMG.FLOAT"`** | Native in-cell image formula (`=SMILES2IMG`) requires Microsoft 365 or Excel 2024+. | Append **`.FLOAT`** to the image formula: `=SMILES2IMG.FLOAT(A2)`, `=SMILES2IMG.FLOAT(NAME2SMILES("Aspirin"))`, or `=SMILES2IMG.FLOAT(INCHI2SMILES(A2))` (scalar property formulas work without `.FLOAT`). |

## 2. `#VALUE!` Error

Excel displays `#VALUE!` when the formula ran, but the input or query string is invalid:

1. **Empty or Over-Limit Input:** Blank/whitespace-only cells and inputs exceeding **16,384 characters** return `#VALUE!`.
2. **Check Chemical Syntax, Valence, Strict Format Isolation & `[style]`/`[highlight]` Options:** Look for unclosed ring numbers (e.g., `c1ccccc` missing the closing `1`), unmatched or empty parentheses (`CC(=O`), bad atomic valence (e.g., neutral pentavalent carbon `C(C)(C)(C)(C)C`), InChI/KET/CDXML strings passed directly to `SMILES2*` (convert InChI via `=INCHI2SMILES(A2)` first, or use `=INCHI2INCHIKEY(A2)`), non-InChI strings passed to `INCHI2SMILES` / `INCHI2INCHIKEY`, invalid SMARTS patterns in `SMILES.MATCH` / `[highlight]` / `align=`, non-`key=value` or unrecognized `[style]` tokens (use space-separated canonical keys like `"theme=bw bg=white label=num,stereo rot=90"` — bare flags like `"bw"` or non-string numbers/booleans return `#VALUE!`), or non-boolean `include_sp` flags in `SMILES2TPSA` (use `TRUE`/`FALSE` or `1`/`0`).
3. **Empty or Merged Cells:** When referencing a merged range, always point to its **top-left cell**.
4. **Inspect Exact Parser Logs (`Diagnostics`):** Click **`[SMILES]` ➔ `[Diagnostics]`** on the ribbon to read the failing formula function name and exact RDKit / EPAM Indigo parser error message (for example, `SMILES2IMG: Indigo: ...`).

<FeatureMedia id="excel-diagnostics-dialog" />

## 3. `#N/A` Status, Brief Blank Cell & Guardrails

* **Brief Blank Cell During Async Rendering (`=SMILES2IMG`):** When rendering an uncached structure for the first time, `=SMILES2IMG` stays briefly blank (`""`) while the queued image update completes, then **automatically replaces the cell** with the rendered image.
* **`Online Lookup: OFF` (Default) for Unlisted Names/CAS (`#N/A`):** `func_SMILES2IMG` ships Offline-by-Default (`[SMILES]` ➔ `[Online Lookup: OFF]`) for every new or untagged workbook. Built-in 115 compounds (`Aspirin`, `Caffeine`, `THF`, `50-78-2`, etc.) and previously cached entries work offline, while unlisted compounds return `#N/A` with a single non-intrusive `func_SMILES2IMG` toast and a `Diagnostics Log` entry. Click **`[SMILES]` ➔ `[Online Lookup]`** to switch it **`ON`** for that workbook (`Workbook.CustomXMLParts`)—all `#N/A` name/CAS lookup formula cells (`=NAME2SMILES`, `=SMILES2NAME`, `=CAS2SMILES`, `=SMILES2CAS`, `=CAS2NAME`, `=NAME2CAS`, including composed `=SMILES2IMG(...)`) in that workbook **recalculate automatically** while other open `OFF` workbooks remain isolated! *(If locked by `SMILES2IMG_OFFLINE=1` or corporate GPO, the button displays `Online Lookup (Locked)` — see [Enterprise Offline Lock](/guide/enterprise-policy).)*
* **Unknown Names & Invalid CAS Numbers (`#VALUE!` / `#N/A`):** `CAS2SMILES` and `CAS2NAME` reject invalid CAS format or check digits (e.g., `"50-78-3"`) locally as `#VALUE!` with zero network traffic. Even when `Online Lookup` is `ON`, misspelled names not found on PubChem or invalid numeric triplets on `NAME2SMILES`/`NAME2CAS` return `#N/A` cleanly.
* **Queries, Reactions & Organometallic Guardrails (`#N/A`):** Passing query atoms / R-groups (`*`) or reaction schemes (`>>`) to single-molecule scalar property functions (`=SMILES2MW`, `=SMILES2LOGP`, `=SMILES2FSP3`, etc.) returns `#N/A` instead of miscomputing a false number. Complexes containing transition metals, lanthanides, or actinides (e.g., Cisplatin, Ferrocene) also intentionally return `#N/A` on Crippen `LogP` and Ertl `TPSA` while `MW`, `Formula`, and `ExactMass` remain computed accurately.

## Related Guides

- [**Image Sizing & .FLOAT**](/excel/troubleshooting/image-sizing) — Resize small structure cells cleanly and handle Excel 2016–2021 `.FLOAT` shapes
- [**All 22 Functions**](/excel/formulas) — Verify exact formula signatures, return data types, and style keywords
