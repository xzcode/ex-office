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

Not yet included: wildcard matching, search by formatting, displayed/cached-value search, formula editing by replacement, selection-only scope, automatic expansion of hidden rows/columns, and Word/PowerPoint find/replace. Original-file saves still follow the existing format/profile validation; no whole-document write restriction has been removed by this feature. User-facing labels are present in all 22 candidate locales; formal human terminology review is still open.

## Evidence

Targeted unit cases cover literal and whole-cell matching, sparse coordinates, across-sheet atomic undo/redo, numeric type/format preservation, skipped formula sources, rich-text run preservation and native XLS/XLSX reopen. Local TypeScript, architecture, build and 22-catalog validation passed. Sandboxed Linux Electron smoke verified worksheet/workbook navigation, match options, cross-sheet replacement, one-step undo/redo and dependent formula recalculation; independent processes and fixed headers also passed. Exact candidate cross-platform CI remains the promotion gate.
