# M45 — advanced data processing and bounded what-if tools

Base: M43–M44 PR #35 exact-source CI 51505248031 passed verification, independent interoperability and Windows/macOS/Linux package installation checks; merged as fc87136e6475115d7cb830ea7fe8d09ad1665a8b. M45 does not change the version or release.

## Implemented

- Text to Columns: one literal text source column, single-character separator with quoted fields/doubled quotes or explicit fixed-width Unicode code-point cuts, bounded output, preserve literal text including leading zeroes and formula-looking strings, explicit destination and overwrite option.
- Remove Duplicates: selected key columns, optional header and case sensitivity, typed comparisons, stable first-record retention, move complete literal cell records/formatting within the selected rectangle; clear the tail without deleting whole worksheet rows or shifting unrelated coordinates.
- Clean Text: TRIM-style ASCII spaces, removal of C0 control characters, combined cleaning, uppercase and lowercase. Numeric values remain unchanged. Rich text transformations requiring destructive formatting loss are rejected.
- Consolidate: 2–8 same-sized local ranges, including cross-sheet sources; positional SUM, numeric COUNT, AVERAGE, MIN and MAX; optional identical header row and column verification. Output contains static scalar results, no external queries or hidden links.
- Flash Fill: original bounded deterministic pattern inference from at least two distinct text examples, one/two input columns, case transformations, first/last token extraction, joining and common prefix/suffix rules; preserve examples and only populate empty destinations. Reject ambiguous or unsupported patterns.
- Goal Seek: one existing literal numeric changing cell and one formula cell, distinct addresses, finite target and explicit search bracket. Repeated independent evaluation by the actual formula engine, bracketed bisection, verified residual tolerance, no mutation during preview, no invented convergence. Discontinuities without a valid solution, errors, unsupported formulas and missing bracket fail explicitly.
- What-if: actual independent recalculation for at most 64 one/two-variable scenarios. Static output table, changing cells stay unchanged. Does not emit native Excel dataTable formulas or persist scenario-manager definitions.
- Seven Data ribbon controls and shared revision-bound preview/apply dialog, with source and destination selection, preview table, changed cell count, duplicate row count, explicit overwrite consent and one undoable transaction. Uses the existing protection, validation, spill and pivot-aware editor gate. Data-tool source reads check the current calculation for derived spill overlap. No extra dependencies; candidate catalogs in all 22 UI locales.
- Result cells use the existing XLSX and supported BIFF8 native writer, not a new opaque document feature.

## Boundaries

Literal text/data ranges only for the transformations; formula rows are not moved or interpreted as text. Merged, hidden, actively filtered, pivot-owned and native-table output regions are guarded. Duplicate removal compacts just the selected rectangle; it is not a structural row deletion. Consolidation is positional, not category-union or linked consolidation; COUNT counts numeric values. Flash Fill is a limited deterministic example language, not general Excel pattern inference. Scenario calculation is bounded to 10,000 source cells, 128 evaluation calls, 2 million calculation steps, an injected UI time budget, and 64 table scenarios; scalar numeric results only. Hidden formulas and changing cells feeding materialized pivot sources are guarded. Goal Seek requires explicit brackets and does not promise arbitrary nonlinear/discontinuous roots. Scenario tables are static snapshots. Source formats and formulas are not silently replaced unless the user explicitly enables destination overwrite; ordinary source metadata is retained. The preview is bounded to 12x12 cells and truncated long display strings. Full Excel parity, native what-if Data Tables, Scenario Manager, Power Query, Solver and external connectors remain open.

## Evidence

Eight focused regression tests passed, including no-op previews, atomic undo, collision/lock/validation guards, typed output, quote/fixed width and Unicode, stable duplicates, aggregation, example inference, verified root solving and two-variable results. Independent openpyxl-authored source, native XLSX source preservation and readback, and xlrd BIFF8 output with the equivalent supported scalar model and formula caches passed. The prior M44 exact-source gate passed.

Final full local check 720/720, TypeScript/architecture and desktop build passed. Real sandboxed Linux four-app smoke passed all seven actual M45 UI workflows, split undo/redo, goal seek, two-input simulation and native XLSX/PPTX save/reopen, alongside M34–M44 regression controls. Exact-source three-platform CI remains required.
