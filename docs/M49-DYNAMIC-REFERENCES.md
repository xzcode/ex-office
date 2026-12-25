# M49 — dynamic references, first candidate

Base: exact M48 source tree bdf3c921aa85ac2cb9072439e810e57454d4bcb6, PR #37. M49 is isolated on its own branch while M48 native acceptance runs.

## Implemented

- INDIRECT: local workbook A1 text, quoted sheet names, absolute references, single rectangular ranges and admitted static defined reference names. Reject arbitrary formula expressions and external workbooks; no external access.
- OFFSET: reference or rectangular source, rows/cols and optional positive height/width, nested dynamic references. Bound coordinates to the admitted workbook grid.
- Runtime range values preserve reference semantics for admitted aggregate and metadata consumers; single-cell dynamic reference results dereference without unnecessary spill metadata. Bounded multi-cell results use the existing spill path.
- Recalculate conservatively on each calculation request when either function appears in a cell or defined name; dependent formulas and changing target coordinates are included. Preserve the existing sparse incremental path for workbooks without dynamic references.
- Runtime circular reference detection, function catalog, argument wizard metadata, XLSX formula and cache save/reopen. Two additional names, 369 registered total; 197 BIFF8 IDs unchanged.

## Evidence

TypeScript passed. Focused M49/M48/M38/M32/SHT-03/SHT-04 combined suite: 144/144 passed, including dynamic target retargeting, target edits, cross-sheet references, nested references, reference metadata, runtime cycles, invalid/external text, function wizard metadata, and XLSX cache save/reopen. Existing incremental scalar and spill tests pass.

## Boundaries and next steps

A1 single-rectangle profile only; R1C1 is explicitly uncomputed, unsupported compound/external references are not evaluated. Dynamic-reference workbooks use whole-workbook conservative recalculation, not a fully optimized dynamic dependency graph. Full reference coercion and metadata behavior, native BIFF8 reference-returning classes, dynamic auditing and explicit structural-reference cases still require verification. NOW/TODAY/RAND/RANDBETWEEN and per-calculation stable entropy/time semantics remain next; actual reference Excel, independent interop, native application and three-platform exact-source CI remain mandatory. No release/version mutation.

## Second candidate — volatile calculation and R1C1

M48 exact-source CI 51741083146 completed all required three-platform jobs; PR #37 merged as 9b5d6596be4cf509faad5e45a385305fd5cdd001.

- R1C1 single-cell and rectangular absolute, mixed and bracket-relative references in INDIRECT(...,FALSE), using the formula/preview anchor and internal sheet resolution. Out-of-bounds and external references rejected; entire-row/column R1C1 and multi-area references are not admitted.
- NOW/TODAY use one local civil clock sample per calculation, with both date systems and fractional day. RAND/RANDBETWEEN use independent draws per call site and repeated lexical invocation, cached across spill-stabilization passes. Each new calculate request uses fresh samples; nonvolatile scalar cells retain sparse incremental calculation. Named volatile formulas use a conservative workbook recalculation.
- F9 on the grid invokes the existing Calculate action, without replacing formula source or interfering with active editing. Existing UI language is retained.
- Native XLSX exchange and cache readback verified. 373 names (including aliases), six new M49 names; native BIFF8 ID count remains 197. Legacy volatile/reference-returning operand classes remain protected. Date/time formatting is not automatically applied to General cells. No continuous ticking or new calculation-mode settings are asserted.

TypeScript, architecture, 156/156 focused regressions, independent XlsxWriter/OpenPyXL source and cache roundtrip in both date systems, native desktop build passed. Integrated packaged smoke includes the new workflow. Real Excel parity, full platform CI and native legacy token admission remain open. No public release/version mutation.

Reference contracts: https://support.microsoft.com/en-us/excel/functions/indirect-function ; https://support.microsoft.com/en-us/excel/functions/now-function ; https://support.microsoft.com/en-us/excel/functions/today-function ; https://support.microsoft.com/en-us/excel/functions/randbetween-function ; https://support.microsoft.com/en-au/excel/functions/rand-function .

Native Linux sandboxed Electron smoke passed: actual dynamic reference retargeting, R1C1, NOW/TODAY, RAND/RANDBETWEEN, F9 refresh without formula source replacement, and native XLSX save. Reproducible with scripts/smoke-m49-volatile.mjs; the same workflow is integrated into the packaged acceptance suite.

Final local npm run check passed 915/915 (no failures or skips), TypeScript and architecture checks passed.
