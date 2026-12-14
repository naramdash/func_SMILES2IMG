# 2. Dark Mode, Candidate Cards, Deck Restyle

Render crisp white-ink chemical structures over dark navy, slate, or gradient slides without white rectangles—and switch a multi-slide presentation between Dark Mode, bright seminar templates, and monochrome handouts using Style Presets.

## 1. Two Ways to Avoid White Boxes on Dark Slides

Standard screenshots leave white boxes on dark conference themes. With `func_SMILES2IMG`, both background and ink adapt to the slide theme:

<FeatureMedia id="powerpoint-slide-dark-mode" />

* **Method A — Before Inserting (Ketcher / Mol\*):** Switch Ketcher's top bar to **`[Background: Transparent]`** (or Mol\*'s **`BG: Transparent`**) before pressing <kbd>Ctrl</kbd> + <kbd>Enter</kbd>.
* **Method B — After Inserting (`Style Presets ∨`):** Select one or more shapes (or leave nothing selected to update the **entire deck**) and click **`[SMILES]` ➔ `[Style Presets ∨]` ➔ `[Dark Slide (Pastel Color)]`** or **`[Dark Slide (Pure White)]`** (or click **`[Style Presets]`** top button to preview and customize all 13 keys live).

## 2. 4-Card Lead Candidate SAR Grid Recipe

Build polished Hit-to-Lead and SAR comparison slides where structures, potency tags, and ADME summaries line up cleanly:

<FeatureMedia id="powerpoint-slide-candidate-grid" />

1. Set a dark slide background (`#0F172A` slate or `#1E293B` navy) and draw 4 equal rounded-rectangle cards side by side.
2. Add each candidate via **`[Paste Structure]`** (select a typed SMILES/name TextBox) or **`[Insert / Edit Structure]`**, then align the structures horizontally.
3. Click **`[SMILES]` ➔ `[Style Presets ∨]` ➔ `[Dark Slide (Pastel Color)]`** (or **`[Dark Slide (Pure White)]`**) so all 4 cards share identical crisp line weight and transparent backgrounds (`Tags["STYLE"]` stays persisted across double-click Ketcher edits).
4. Click each structure and choose **`[SMILES]` ➔ `[Molecule Info]` ➔ `[Copy as Multi-Line List]`** (or **`Copy Molecular Weight`** / **`Detailed Window`**) to paste verified Formula, MW, LogP, TPSA, and `Fsp3` metrics into the text area below.
5. **Tweak Substituents Without Re-Aligning:** **Double-click** any card's molecule anytime to modify R-groups in Ketcher—when applied, the structure stays centered inside its original card footprint.

## 3. Switch an Entire Presentation's Theme (`Style Presets`)

Reusing slides from a dark conference deck inside a white lab-meeting template or printed handout takes one Style Presets pass across every slide:

<FeatureMedia id="powerpoint-slide-batch-style" />

1. **Choose Your Scope:**
   * **Entire Presentation Deck:** Click empty slide canvas (nothing selected). Every 2D molecule and `KET` reaction across **all slides** updates automatically (`Mol*` 3D objects stay untouched).
   * **Selected Shapes Only:** Hold <kbd>Shift</kbd> and click specific structures to restyle only those candidates.
2. Click **`[SMILES]` ➔ `[Style Presets ∨]`** and pick the matching preset (or click **`[Style Presets]`** / Right-Click ➔ **`Edit Style...`** to open the live-preview **Style Editor** — see [Style & Export Reference](/editor/publishing) for exact specs):
   * **`Dark Slide (Pastel Color)` / `Dark Slide (Pure White)`** — Transparent BG + high-contrast pastel CPK or pure white bold ink for dark decks & projectors
   * **`Presentation (Bold Color)` / `Standard Color`** — Transparent BG + bold (`2.0`) or standard IUPAC CPK colors for bright templates & posters
   * **`ACS Journal (1996 B&W)` / `Patent (Bold B&W)` / `Exam / Expanded (Full H B&W)`** — Transparent BG + pure black monochrome ink for printed handouts, patent drawings & class worksheets
   * **`Textbook (All-C Color)` / `ACS Journal (1996 Color)`** — Transparent BG + CPK color with all carbons shown (lectures) or ACS thin geometry (color journals/theses)
   * **`Customize Style... (Preview)`** — Open the live **Style Editor** to set an opaque white card (`bg=white`), `Wiley` preset, custom `ink=`, CIP stereolabels, or SMARTS highlighting

::: warning Grouped Shapes Are Skipped by `Style Presets`
PowerPoint `Style Presets` scans top-level slide shapes. If you **Grouped** (<kbd>Ctrl</kbd> + <kbd>G</kbd>) a molecule with its card text box, **Ungroup** (<kbd>Ctrl</kbd> + <kbd>Shift</kbd> + <kbd>G</kbd>) before running **`[Style Presets]`**, then re-group afterward.
:::

## Related Guides

- [**1. 2D Structures & Reaction Slides**](/powerpoint/slides-structures) — TextBox conversion, Ketcher reactions, and double-click editing
- [**4. A0 Posters (SVG), Q&A, Podium Sharing**](/powerpoint/publishing-qa) — Copy vector SVG for A0 posters and prepare speaker notes for Q&A
- [**Dark Slides & Grouped Shapes Troubleshooting**](/powerpoint/troubleshooting/dark-slides) — Fix white boxes, low-contrast bonds, or skipped grouped shapes
