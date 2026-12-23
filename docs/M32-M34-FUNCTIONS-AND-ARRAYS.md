# M32–M34: function arguments, lexical formulas and dynamic arrays

Candidate based on M30–M31 merge dcd68c5. No release/version changes.

- **M32:** searchable function argument wizard with required/optional/repeated fields, nested functions, range picker, regional syntax, bounded isolated worker previews and atomic commit/cancel. Expand XLOOKUP/XMATCH to sorted binary search and supported exact/nearest/linear/wildcard modes with sparse access.
- **M33:** LET lexical bindings and immediately invoked/local LAMBDA closures, including nested scopes, bounded evaluation and explicit built-in prefixes when shadowed. No global named-lambda manager or arbitrary external names.
- **M34:** FILTER, SORT, SORTBY, UNIQUE, SEQUENCE and TRANSPOSE; rectangular array literals, array-aware operations, A1# references and derived spill cells. Prevent source overwrite; handle obstructions, shrink/grow, dependent recalculation and geometry changes. Include spill values in selection statistics, TSV and value-only paste. XLSX uses XLDAPR metadata, native array formula bounds, typed caches, scoped future-function prefixes and preserves independent styles. Legacy XLS rejects unsupported modern array constructs rather than inventing BIFF tokens.
- Registry: 105 function names, including aliases and bounded profiles; 22 candidate UI locale catalogs. This is not full Excel compatibility.

## Verification and open gates

Previous candidate full check: 564/565. One assertion assumed prefixed and unprefixed calls must have identical ASTs, before M33 introduced explicit built-in binding. Keep explicit prefix markers and verify canonical import/serialization equality, alongside M33 shadowing regressions. The final targeted M31-native and M33 suite passed 17/17. TypeScript, architecture, development build and independent XlsxWriter/openpyxl XLSX metadata/cache/shrink/style validation passed. See tests/m32*.test.ts, tests/m33-let-lambda.test.ts, tests/m32_array_interop.py and scripts/m32-function-arguments-check.mjs / scripts/m34-dynamic-array-check.mjs.

Final real sandboxed Linux development-runtime four-application smoke passed, including independent editor identities, the argument wizard with nested functions and range selection, spill lifecycle and lexical formulas, actual XLSX/PPTX saves and semantic reopen, duplicate forwarding and independent exit. No full-suite rerun is claimed after the AST assertion correction; exact candidate CI must rerun it.

Real Microsoft Excel recalculation and exact-source Windows/macOS/Linux package/installation verification remain necessary. Regex lookup, unverified locale collation, global named functions, broader higher-order/array functions, legacy CSE and unknown metadata remain unsupported or protected. No production-release acceptance is claimed.
