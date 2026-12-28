# M52 — contextual aggregation, lookup and text utilities, fourth candidate

Previous exact-source CI 52213805355 passed verify, Linux and macOS. Windows remained blocked by external Noto font HTTP 503 despite bounded retries; the first failed request recovered, a different file exhausted retries. This candidate makes the successful verify job upload exactly the ten pinned font/license files as a same-run artifact; package jobs retrieve that artifact and use offline setup verification, rejecting missing or invalid bytes. Existing source URL and hash checks remain. This is not a release or a claim of passing Windows CI.

## Implementation

- SUBTOTAL eleven operation codes and 101–111 variants; AGGREGATE nineteen operation codes and options 0–7, including ranked values and percentiles. Bounded sparse reference traversal, nested aggregation detection, manual row visibility and source-native static filter criteria; worker full/packed transport includes only needed visibility metadata, and filter-key edits outside the aggregate range invalidate affected calculations conservatively.
- LOOKUP vector and rectangular-array profiles with sorted homogeneous keys; TEXTSPLIT bounded rectangular spill, row/column delimiters, multiple delimiters, ignore empty, ASCII-length-preserving case matching and padding; DOLLAR deterministic canonical-US currency text.
- 449 registered names including aliases, 217 native BIFF8 IDs, including DOLLAR 13 and SUBTOTAL 344. Historical inventory 320/355 names (35 remaining); not the complete modern Excel catalog.
- Same-run offline font retrieval and strict manifest verification. No third-party calculation runtime dependency.

## Evidence

Focused M52 utility/finance, M14 worker transport and M31 formula regressions 27/27 passed. TypeScript, architecture, desktop build and local offline resource verification passed. Independent XlsxWriter/openpyxl dynamic-array source/cache and hidden-row roundtrip in both date systems, plus xlrd native SUBTOTAL/DOLLAR readback and Ftab IDs passed. Actual sandboxed Linux grid formula entry, hide/unhide row recalculation, aggregate/lookup, text spill and native save passed. Included in existing packaged checks. The initially incorrect independent expected subtotal was corrected from 18 to 16 using the actual visible inputs 1+4+5+6.

## Boundaries

Native filter formulas in criterion cells, transient view-only filters, ambiguous mixed/unsorted lookup and overlapping delimiter profiles, locale-specific DOLLAR, and metadata-bearing dynamic reference aggregation remain guarded or outside the admitted scope. Formula text extraction is not added: protected/hidden formula handling requires its own source/worker security profile. Financial odd-coupon and further engineering/text functions remain open. Actual reference Excel execution and exact-source three-platform acceptance remain required.

References: https://support.microsoft.com/en-us/excel/functions/subtotal-function ; https://support.microsoft.com/en-us/excel/functions/aggregate-function ; https://support.microsoft.com/en-us/excel/functions/lookup-function ; https://support.microsoft.com/en-us/excel/functions/textsplit-function ; https://support.microsoft.com/en-us/excel/functions/dollar-function .

Full-suite integration initially exposed the pre-existing compound defined name Subtotal colliding with the newly registered SUBTOTAL function. Preserve existing non-callable value-producing definitions, retain distinct bare-name/builtin-call binding, and keep ambiguous callable definitions rejected. Original M38/M39 tests, a dedicated collision roundtrip, and independent M38 interop passed (23/23 targeted).
