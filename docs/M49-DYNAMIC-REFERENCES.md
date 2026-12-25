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
