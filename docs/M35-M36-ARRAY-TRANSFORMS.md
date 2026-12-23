# M35–M36: array transforms and higher-order formulas

Follow-up to PR #32 (M32–M34). Original self-developed engine; no dependency or version changes.

## M34 regression correction

Exact-source CI 51271776829 passed 565/565 automated cases but failed independent Office interoperability: VLOOKUP, HLOOKUP and scalar INDEX were serialized as dynamic arrays when their input included a range. Reproduced on Seoul with the original independent openpyxl corpus. Separate broad invalidation analysis from explicit array-result metadata; mark actual runtime arrays, explicit root array functions and modern array errors. Keep an imported native array anchor when its source formula is unchanged, even when its current result is scalar. No unrelated legacy formula is silently promoted. The native BIFF8 scalar lookup and original independent Office readback tests pass; the M32 array interchange additionally verifies the retained H1 native array identity.

## Implemented profiles

- M35: TAKE/DROP signed row and column selection; HSTACK/VSTACK ordered concatenation and #N/A padding; CHOOSECOLS/CHOOSEROWS integer/vector indices and repeated positions; EXPAND with padding; TOCOL/TOROW traversal and ignore masks; WRAPROWS/WRAPCOLS vector reshaping.
- M36: MAP for same-shaped input grids, REDUCE with explicit or omitted starting accumulator, SCAN with explicit initial accumulator, BYROW/BYCOL and MAKEARRAY. Use the existing lexical environment and bounded evaluator; no JavaScript evaluation or external formula engine.
- All 17 new names are registered in formula completion, argument schemas, examples and controlled native _xlfn exchange. MAP has a repeated array group and required final lambda; CHOOSECOLS/CHOOSEROWS retain their fixed array prefix; TAKE/DROP require at least one axis. Existing 22 locale UI catalogs are reused, with no new hard-coded surrounding UI text.
- Total 122 registered names, including aliases and bounded function profiles. Spill values remain derived and native XLSX caches remain typed. Legacy XLS continues to reject unsupported modern functions.

## Verification

M35 shape/scalar regression tests 8/8 and M36 higher-order tests 6/6 passed. Existing M31/M32/M33 targeted regressions and TypeScript passed. Original independent tests/office_external_compat.py, extended tests/m32_array_interop.py, and new tests/m35_m36_interop.py passed with XlsxWriter-produced inputs and openpyxl readback of recalculated outputs and preserved native metadata. The real sandboxed four-app Linux development-runtime smoke passed the TAKE wizard, spill references, MAP/REDUCE, MAKEARRAY, SCAN, BYROW and actual native XLSX/PPTX saves and independent semantic reopen. Final full npm check: 579/579, TypeScript and architecture passed. Full independent interop rerun stopped in the pre-existing Writer DOC reader test because Antiword is not installed on Seoul; the original failing office_external_compat.py and M32/M35/M36 independent interop were separately executed successfully. Exact-source CI must complete the full interop and three-platform package/installation gates.

## Remaining boundaries

No Microsoft Excel execution oracle or full formal Office acceptance. Fractional dimension/index controls, explicit DROP zero, mismatched MAP input dimensions and omitted SCAN initial accumulator are deliberately uncomputed where Excel behavior is not verified. Higher-order callbacks are local/immediate lambdas; global defined names, arbitrary nested-array outputs, full implicit-intersection semantics, additional financial/statistical/engineering functions and regional collation remain separate work. Retain exact-source full-suite, full interchange and three-platform package/installation gates before merge.

Function contracts consulted: Microsoft Support TAKE, DROP, CHOOSEROWS, EXPAND, TOCOL, TOROW, WRAPROWS, WRAPCOLS, VSTACK, MAP, REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY function documentation.
