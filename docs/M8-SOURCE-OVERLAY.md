# M8 — Source-preserving editor overlay

## Product behavior

The exact native editing profile remains the first choice. For other eligible DOCX/XLSX/PPTX sources, independently recover an ordinary editor model, then analyze whether edits can be applied directly to the source without rebuilding its package. A supported source-overlay session opens in the normal editing workspace. Save and Save As preserve the original format; a separate Save as editable copy action uses the reconstructed model and cannot overwrite the currently authorized original. Formatting or structural changes that the overlay cannot express fail before a filesystem commit rather than silently discarding source data. The displayed layout may be approximate.

## Implementation

- The overlay verifier receives a model snapshot and reconstructs the source projection and source addresses from its authorized immutable input. It never accepts caller-chosen XML or ZIP output.
- XLSX: dependency-free ordinary cell-value edits with independent scalar typing, localized Normal styles and passive modern workbook metadata, copy-on-write shared strings, existing style IDs, new cell/row insertion where source defaults are compatible, merged-subordinate protection and shared-string reference-count repair. All sheet relationships, style definitions and untouched parts remain source-owned. Formula, external, validation, filter, pivot and unknown dependent graphs are excluded from this source-save path; they may still qualify for an explicitly reconstructed editable copy.
- DOCX: compatible direct paragraph or table-cell text slots, retaining original run markup and all auxiliary parts. Unbound internal XML-only custom data and its validated property relationship are preserved, not interpreted; data bindings, protected/hidden/revision/field content and unknown active graphs remain guarded.
- PPTX: unambiguous top-level ordinary text-shape edits, retaining geometry, direct run formatting, images, notes, masters, layouts and every unchanged part. Changes to unsupported shapes, paragraph structure or formatting require the editable-copy path.
- All three overlay saves reopen the output and compare the recovered semantic projection with the requested editor model. The existing source-identity/atomic-commit/backup boundary remains intact. Original view is available before modification, and the four new status/action messages cover all 22 candidate locales.

## Evidence

- Local TypeScript/architecture check and 345/345 core tests; focused overlay cases 3/3; desktop build; dependency audit passed.
- Independent producer verification passed on all three formats: 1,470 cells in three worksheets, shared-reference isolation, common Excel styles, Word small-caps formatting, PowerPoint speaker notes and untouched package parts. Standard interoperability suite includes 20 scripts; all script results appeared in the log, although the combined remote command reached its session timeout and the audit was run separately. The new standalone independent overlay corpus completed successfully.
- Actual sandboxed Linux desktop overlay smoke 3/3: direct original save, second save, source-preserving Save As, reopen, unrelated part byte identity. Existing explicit editable-copy smoke 3/3: refusal to overwrite the source, new-file save, second native save and reopen.
- Original private workbook structure was analyzed; the regression corpus uses independently generated content with comparable metadata and cell counts, not the user's private bytes. The exact original Excel and screenshot-only PPT are not certified end-to-end.

This is not universal original-format fidelity. General copy import remains the fallback; source-backed edits are deliberately narrower than full semantic editing. Continue broadening original-preserving style/structure edits and legacy formats without turning unknown formatting into a whole-document editing blocker. Exact-source cross-platform CI and preview publication remain required. No published dev.5 assets or version numbers changed.


## 2026-11-30 — M8 source-overlay formatting and text coverage

PR #9 merged after its required three-platform CI. This batch broadens the normal source-backed editing path without changing the recovery-copy safety boundary.

- XLSX: append-only copy-on-write XF/style components for supported font family/size/bold/italic/underline/RGB color, solid fill, ordinary borders including diagonals, alignment/wrap, and number formats. Existing font, border, fill, and XF indices/records remain intact. Selected font edits clone the original font so other properties such as strike and unchanged rotation survive; source style IDs remain independent of other cells sharing the original. Explicit fill/border replacement modifies that category only; unknown border semantics are guarded. New supported styled cells, clearing supported style values and native re-projection validation are included. Formula/dependent workbook and rich-string formatting overlays remain limited.
- PPTX: map existing direct text paragraphs and table cells to their actual source text slots, retaining unchanged run markup, notes, layouts, geometry and opaque parts. Multiple existing paragraphs can be edited independently. For a text replacement in a single source slot, grapheme-aligned difference handling preserves neighboring runs. The same narrower single-slot diff applies to Word's existing source-mapped paragraph runs. Ambiguous cross-run edits, changes in paragraph count, and unsupported layout/structure remain copy-only.
- UI notice revised in 22 candidate locales, no new dependencies. Existing main-owned source identity, atomic saves and explicit new-file conversion remain unchanged.
- Verification: local type/architecture/core 347/347; focused overlay tests 5/5; build and license audit passed. Independent standalone producer corpus passed (1,470 cells, appended style records, independent shared cell formatting, original strike/rotation, Word mixed runs, PPT multi-paragraph/table text and notes). Sandboxed Linux actual original-save and editable-copy smoke 6/6, including Ribbon font/fill controls, continuous native save and reopen. The full 20-script interop suite was started separately; exact cross-platform CI is the remaining promotion gate. Source-private samples not certified end-to-end. No version or release change.
