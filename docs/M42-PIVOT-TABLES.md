# M42 — local native PivotTables

Base: M41 PR #34 (0e3566bd9adbaa136f66fcfdc919631c365930ab). CI 51496107443 failed in the historical external-office corpus: admitting color scales exposed a legitimate XlsxWriter hidden column with width="0"; the model uses positive explicit widths. Admit zero width only when hidden, representing the hidden state with no explicit positive width; source-backed unrelated edits preserve the original column XML. The independently authored hidden-sheet protection and full external Excel/Word/PPT corpus passed again. PR #34 remains the integration branch until exact-source CI passes.

## Implemented

- Original bounded local rectangular pivot-source reader, unique headers, typed cache records and row/column grouping, sum/count/average/min/max, grand totals and optional single report-filter field with selected typed item or All.
- Field manager in the Data ribbon: choose source worksheet/range, load headers, row/column/value/filter assignments, aggregate, destination worksheet or new worksheet, output anchor and native pivot identity. Refresh, change layout/filter and remove are transactional; pivot output is marked read-only, with header/total styling as derived UI.
- Changed literal source values refresh affected pivot outputs inside the same editor command, with one undo/redo unit. Protect occupied expansion destinations, merged areas, dependent sources and unsupported structural edits. Source and report cells remain native worksheet data, usable by ordinary formulas on other worksheets.
- Genuine SpreadsheetML pivotTableDefinition, pivotCacheDefinition, pivotCacheRecords parts, typed shared-axis items and inline measure records, workbook cache registry and internal relationships. Source-backed save retains unchanged pivot parts and unrelated package data; refresh/reconfiguration rebuilds the admitted native graph and removes unused old cache parts.
- Strict import recognizes the complete emitted local profile, including independently authored native parts with different cache IDs, part paths and relationship IDs. Recompute and validate source, cache metadata/records, field items and materialized output; unknown or stale graphs are protected. Never silently replace unsupported pivot parts with plain cells. Reject legacy XLS conversion. No version/dependency/release changes.
- 22 candidate UI locale catalogs.

## Boundaries

Initial supported profile: up to 8 tables per workbook, one per destination worksheet; one row field, optional column field and optional single report-filter field, one value field. Source is a fixed local literal-cell rectangle (2–32 columns, up to 10,000 data rows and 100,000 source cells), at most 128 visible axis groups and 4,096 output cells. Case-variant grouping labels, source-sheet formulas/spills, source errors, shared/external/OLAP caches, multiple measures/hierarchical axes, calculated fields, slicers, grouping by time intervals, drill-down, arbitrary external pivot layouts and complex structural rebasing are outside this candidate. Destination worksheet cannot also have chart/table/AutoFilter graphs. Relative structures are protected. Excel-specific collation, empty/non-numeric measure semantics and visual layout are not asserted to be exact. Captions use standard English workbook content independent of UI locale. Real reference Excel execution, BIFF8 and native three-platform CI remain open.

## Evidence

Six focused regression tests passed (grouping, five aggregates, filter, source refresh and undo, collision/protection, native graph roundtrip/update/removal/addition). Independent Python-authored SpreadsheetML fixture admitted and refreshed; independent openpyxl recognizes native pivot/cache/fields/records in saved and generated workbooks. Unsupported pivot metadata remains protected. M41 external-office corpus passed after zero-width hidden column correction.

Reference: Microsoft Learn, Working with PivotTables, https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/working-with-pivottables ; ISO/IEC 29500-1 SpreadsheetML pivot components.

Final full local check 700/700, TypeScript/architecture and desktop build passed. Real sandboxed Linux four-app smoke passed M34–M42 workflows including actual native PivotTable creation, source refresh, undo, filter/aggregate changes, output ownership and native XLSX/PPTX save/reopen. Exact-source three-platform CI remains required.
