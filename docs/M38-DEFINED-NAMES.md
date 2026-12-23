# M38 — defined names and reusable LAMBDA

Base: M37 accepted via PR #32, exact-source CI 51298284044, merged d63467bbe721dd40557a3165ce0138df1b5d93cd. The public dev.9 release is unchanged.

## Implemented candidate

- Workbook-wide and worksheet-local names with case-insensitive identity and local precedence, optional comments, validation and atomic undoable CRUD.
- Explicit sheet-qualified absolute cell/range references, constants and supported formulas. Reusable named LAMBDA, lexical parameter isolation and scope-aware recalculation, preserving the existing invocation-depth guard.
- The Formulas ribbon opens a localized Name Manager (22 candidate locales). Create a name from the selected range, inspect the current reference and usage counts, edit or remove unused definitions. Safe rename rewrites bound references while preserving LET/LAMBDA local variables.
- Native XLSX workbook definedName entries, localSheetId, comments, LAMBDA future-function exchange, calculated values and independent readback. Preserve filter database names and untouched source parts. Admit the optional named-range extended-properties vector and update it on identity changes.
- Workbook/worker transport carries names and conservatively invalidates named workbooks on relevant changes.

## Evidence and limitations

- tests/m38-defined-names.test.ts: seven focused cases covering scope, calculation, rename/undo, rejected ambiguity, worker transport and XLSX.
- tests/m38_interop.py and tests/m38-interop.mjs: independently authored XlsxWriter fixture and openpyxl readback; untouched save, changed calculation cache, local/global definitions and named LAMBDA; imported range rename updates the extended-properties title.
- Desktop smoke includes real Name Manager creation, calculation, named LAMBDA rename and native XLSX save/reopen.
- Absolute sheet-qualified definition references only; relative names, explicitly sheet-qualified local-name uses, opaque native definitions, and name/table/function conflicts remain outside this profile. A used name cannot be deleted or moved to a conflicting scope. Unknown formulas or lexical capture block unsafe renaming. Sheet insertion/deletion/rename/duplication/reordering and row/column structural edits are guarded when names exist until safe rebasing is implemented. Legacy XLS conversion with defined names is rejected rather than dropping definitions. Conservative recalculation is not a fine-grained dependency optimization. Actual Microsoft Excel execution and full native package/installation acceptance are separate gates. No release, dependency or version change.
