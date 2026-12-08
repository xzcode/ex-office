# M9 — Microsoft Office-inspired editing workflows

## Baseline and priorities

Dev.8 is the released baseline: EX DOC, EX XLS and EX PPT remain independent native apps with shared source code. M9 broadens daily editing and format fidelity without embedding Microsoft Office or changing persistent document identities. Use Microsoft's public support documentation as a behavioral reference, not proprietary code. Continue to separate safe source-preserving save, reconstructed editable copies and unsupported/protected inputs.

| Batch | Planned scope |
| --- | --- |
| M9.1 | EX XLS find/replace, workbook navigation and reversible batch edits |
| M9.2 | EX XLS sort/filter, native table and selection workflows |
| M9.3 | EX DOC find/replace, navigation and everyday text editing |
| M9.4 | EX PPT find/replace, slide/object navigation and everyday presentation editing |
| M9.5 | Broaden original-format compatibility for ordinary documents and independent producer fixtures |

This is an implementation order, not a claim of full Office compatibility or a complete roadmap. Later batches may be split based on semantic preservation and format fidelity.

## M9.1 — search and replace (SHT-02)

Reference: [Microsoft Support — Find or replace text and numbers on a worksheet](https://support.microsoft.com/en-us/excel/get-started/find-or-replace-text-and-numbers-on-a-worksheet). EX XLS now has a Home/Editing entry and Ctrl+F / Ctrl+H (Command+F / Command+Shift+H on macOS) in its regular editable workspace. Search matches literal source text, raw numeric values, formula expressions, booleans and errors. Choose current worksheet or workbook, match case and match entire cell. Find next cycles matches; Find all provides a paginated list with location and preview, and selecting a cross-sheet result navigates to the actual worksheet and cell.

Replacement works on text and numeric cells. A literal replacement remains text rather than creating an executable formula. Numeric cells must retain their type (or be cleared), or the transaction is rejected. Untouched cell formatting and rich-text run styles are preserved, inserted text inherits the first matched run. Formula, boolean and error matches are find-only and counted as skipped by a batch containing replaceable cells. Replace all applies one transaction across the workbook, with a single undo/redo; no mutation occurs if the plan fails. Recalculation and original-format saving continue to use the existing model/format service and capability boundaries.

Not yet included: wildcard matching, search by formatting, displayed/cached-value search, formula editing by replacement, selection-only scope, automatic expansion of hidden rows/columns, and Word/PowerPoint find/replace (subsequently added in M9.3/M9.4). Original-file saves still follow the existing format/profile validation; no whole-document write restriction has been removed by this feature. User-facing labels are present in all 22 candidate locales; formal human terminology review is still open.

## M9.1 evidence

Targeted unit cases cover literal and whole-cell matching, sparse coordinates, across-sheet atomic undo/redo, numeric type/format preservation, skipped formula sources, rich-text run preservation and native XLS/XLSX reopen. Local TypeScript, architecture, build and 22-catalog validation passed. Sandboxed Linux Electron smoke verified worksheet/workbook navigation, match options, cross-sheet replacement, one-step undo/redo and dependent formula recalculation; independent processes and fixed headers also passed. Exact candidate cross-platform CI remains the promotion gate.

## M9.2a — data region, sort and temporary filter

The Data ribbon includes region selection, sort, filter and clear filter. Sort uses a contiguous selected region (or detects one from the active cell), one transaction, optional header row, up to eight priority keys, ascending/descending order, stable row order for ties and blank-last handling. Text, numbers and available calculated formula results can be used as keys. Whole cells move with styles and relative formula references; absolute references stay fixed. Merged or manually hidden rows within the sort range are rejected rather than silently corrupted. XLS and XLSX round-trip tests cover the sorted data and formulas.

Per-sheet filters support multiple AND conditions, including equal, contains, greater than, less than, blank and nonblank. Predicates use source values (including formula source text), not displayed calculation results. The temporary filter projects hidden rows into the worksheet view without changing persisted dimensions or deleting cells. Navigation, visible-row copy and find/replace honor the active filter. Single visible-cell edits remain available; bulk paste and structural operations require clearing the filter. A visible status and clear action explain the state. All 22 candidate locale catalogs include the new controls. The operation selection limit is 100,000 cells; this is not a workbook storage limit.

This is not native Excel AutoFilter persistence or table object support. Those remain M9.2b work, along with criteria parity and additional native format fixtures. No version bump or published release change.

Evidence: local typecheck, architecture and build passed; 23/23 focused model and catalog tests passed. The sandboxed Electron four-application smoke passed data region selection, whole-row sorting, recalculation, atomic undo/redo, multi-condition filtering, hidden-row navigation, visible copy/find and clear filter. Packaged preview verification includes the same workflow; exact candidate three-platform CI is the merge gate.

## M9 completion candidate — native data, text and interoperability

M9.1 and M9.2a are merged after successful Windows/macOS/Linux CI (PR #15, #16). The following changes complete the remaining bounded M9 implementation in one candidate; exact-source CI is still required before promotion.

- **M9.2b:** XLSX worksheet AutoFilter persists ordinary value/contains/numeric comparison/blank/nonblank criteria, including multiple AND columns. The file writer emits filter metadata and derived row visibility; removing a filter restores visibility without deleting data. Ordinary native Excel table parts, relationship entries, content types, table IDs, range, headers and built-in style metadata round-trip. The Data ribbon supports table creation and conversion to a normal range, updates header metadata when a cell changes, and prevents unsafe structural edits. Unmodified table parts and relationships retain their original bytes. Legacy XLS continues to offer temporary filters; native table/AutoFilter export to binary XLS is explicitly rejected rather than silently discarded.
- **M9.3:** EX DOC searches body and table-cell paragraphs, offers case-sensitive literal search, paginated matches and actual paragraph/page navigation, single replacement and atomic replace all with undo/redo. Replacements preserve unaffected rich-text runs and grapheme boundaries.
- **M9.4:** EX PPT searches slide text boxes, nested groups and table cells, locates slide/object and supports single/batch replacement with one-step undo/redo. A table match locates the containing table shape; individual-cell editor activation is not yet implemented. Text-frame fitting is recalculated for affected slides.
- **M9.5:** A new independent producer/readback suite uses openpyxl, python-docx and python-pptx. Ordinary external XLSX range filters and native tables, DOCX mixed-format text, and PPTX cross-slide text are edited, saved in their original format and independently reopened. The tests verify values, text formatting and source-owned table graph preservation. The new suite joins the existing interoperability gate.
- All new controls have entries in 22 candidate locale catalogs; human terminology review remains open.

### Explicit boundaries

The initial native XLSX profile is intentionally limited to ordinary tables without calculated/total columns or structured-reference formulas, and at most one active native filter per sheet. Complex filters, multiple values in one column, filter keys containing formulas, overlapping manual hidden rows, combined chart/table graphs on a sheet, and unsafe structural operations are not enabled. Table styles are represented by their native metadata with an approximate header/banding preview. There is no promise of full Excel rendering parity. The XLS view-only filter remains available. Text search does not span paragraph boundaries, perform wildcard or regular-expression searches, or search Writer headers/footers and other background stories. Unsupported source structures continue through the existing compatibility/copy/protection policies. These limits remain future compatibility work; they are not silently removed or represented as full Microsoft Office parity.

### Candidate verification

Local targeted model/locale cases: 27/27 passed. Independent external-producer/native-format readback: four new cases passed. Typecheck and architecture verification and desktop build passed. Real sandboxed Linux Electron smoke passed four independent application processes, Writer multi-paragraph search/replace/undo/redo, Slides cross-slide search/replace/undo/redo, spreadsheet fixed headers, workbook search and atomic replacement, sort/filter/table workflow, same-editor duplicate handling and independent exit. The same editing workflows and native XLSX save/reopen assertions are wired into the packaged preview verifier. The remaining acceptance gate is exact-candidate Windows/macOS/Linux CI. No version, dependency, branding or published release change.
