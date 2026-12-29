# M52 — text width, currency words, cell information and pivot data, sixth candidate

Fifth-candidate CI 52264323882 passed verify and native Windows/Linux acceptance. The macOS job was cancelled without application failure. Preserve that candidate and use a separate sixth-candidate branch so the preceding source-correlated gates are not overwritten. No release change.

## Implemented

- ASC, JIS/DBCS: explicit Japanese ASCII/fullwidth and katakana mappings including voiced/semi-voiced pairs; no blanket normalization of unrelated Unicode. BAHTTEXT: deterministic Thai currency words and satang rounding within the bounded amount profile.
- LENB, LEFTB, RIGHTB, MIDB, FINDB, SEARCHB, REPLACEB: actual ASCII-invariant text and search/wildcard semantics. Locale-dependent non-ASCII byte interpretation fails closed rather than using UTF-8 byte counts. Ten independently confirmed native BIFF8 IDs (ASC, DBCS, BAHTTEXT and seven legacy byte functions); JIS remains an XLSX name, not a duplicate BIFF8 ID.
- CELL with explicit reference: address (same sheet), row, col, type, contents. Host path, layout/format/protection and selection-dependent info types remain uncomputed.
- GETPIVOTDATA: query existing admitted materialized native pivot, matching data field/caption, visible row, column, intersection, grand total and selected page filter. Revision-bound packed/full worker metadata includes pivot definition; pivot refresh, removal and source changes invalidate contextual dependents. No OLAP, external or unsupported cache layout.
- Registry 468 names including aliases and 227 native BIFF8 IDs; historical inventory 336/355 (19 remaining), not a complete modern Microsoft 365 inventory.

## Evidence

TypeScript and architecture/build passed. Five dedicated regression groups cover width/Thai/byte text, CELL, pivot queries, full/packed metadata and dependency invalidation/removal/undo, native XLSX and ten legacy function IDs. Existing M42 and M14 groups and M52e checks were exercised. Independent XlsxWriter/openpyxl edited text formulas and caches in both date systems, xlrd text cache/IDs, and independently authored M42 native pivot with new GETPIVOTDATA queries and refreshed caches passed. Actual sandboxed Linux native application verified all text/CELL functions, report query source edits and dependent recalculation, saved formula/source caches. Integrated text checks and filtered-pivot queries into packaged acceptance. Initial test fixture cache-key mismatch corrected to use reopened sheet ID; text-source change legitimately updates sharedStrings.xml. No actual Excel runtime used.

## Boundaries

Canonical Japanese width conversion, bounded BAHTTEXT amount and ASCII-only byte functions are explicit partial profiles; locale-specific code pages, unsupported CELL metadata and external paths, general multi-measure/OLAP/blank ambiguous pivot groups and complex references remain outside the admitted profile. Actual reference Excel and three-platform exact-source acceptance remain required. No release/version mutation.

Reference contracts: https://support.microsoft.com/en-us/excel/functions/asc-function ; https://support.microsoft.com/en-us/excel/functions/dbcs-function ; https://support.microsoft.com/en-us/excel/functions/bahttext-function ; https://support.microsoft.com/en-us/excel/functions/cell-function ; https://support.microsoft.com/en-us/excel/functions/getpivotdata-function .
