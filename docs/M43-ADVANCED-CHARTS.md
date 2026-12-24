# M43 — advanced native charts

Base: M41–M42 PR #34 passed exact-source CI 51499361903 (verify, full independent interoperability, Windows/macOS/Linux native packages and installation), and merged as bbdd45a170418ddbe7d223324f3604aa1c32ff93.

## Implemented profile

- Eight native chart kinds: clustered columns, horizontal bars, standard lines, standard areas, pie, doughnut, XY scatter with numeric X and marker points, and column/line combination. The combo uses an ordered column-series prefix and line-series suffix with shared category axis and optional secondary value axis.
- Native plain chart and axis titles, right/default, left, top, bottom or absent legend, show-value data labels, numeric minimum/maximum/major unit, series RGB colors, doughnut hole size, and explicit anchor/width/height. Category axes remain categorical except the numeric scatter X axis.
- Chart manager supports new charts, type changes, updating existing properties, removal, geometry and colors. Double-click/keyboard Enter on an existing chart opens its property editor. Transactional edits preserve existing category and value vectors, undo/redo, and offsets when the anchor stays unchanged. Structural edits use the existing rebasing protections.
- Original SVG grid overlay renders real revision-bound values, bar/area/ring/scatter/combo geometry, separate secondary-axis scale, titles, legends and bounded data labels. Source values remain independent of chart properties. Missing formula results are not fabricated; the bounded preview limits charts to 200 source rows and labels to 24 plotted positions per series.
- Native DrawingML chart parts extend the closed graph profile, including actual native bar/area/doughnut/scatter/chart groups, labels, plain rich-text titles, solid series colors, explicit axes and combination with independent value-axis IDs. Source-only cell edits preserve all original admitted chart graph parts byte-for-byte; metadata changes rebuild the represented graph with stable source references.
- 22 candidate locale catalogs; no new production dependencies. Original implementation, no Office suite engine or Microsoft artwork.

## Verification and boundaries

Six focused M43 tests passed: eight-kind roundtrip, dual axes and property serialization, edits/undo, axis/ring validation, source-preserving native graph update and opaque chart protection. The 19 prior chart/format/statistics regressions passed. Independent openpyxl-authored advanced bar/area/doughnut/scatter charts imported and edited; independent reader identified all eight generated chart structures, native combo/secondary axes and titles, series colors, labels and geometry. Unsupported log axis remains protected.

This is a bounded native profile, not full reference-Excel equivalence. Only local single-column category/value vectors, up to 16 series (one for circular types), basic standard chart groups, plain titles, standard legend positions, simple data labels and opaque RGB colors are editable. Cached/opaque chart series, external and cross-sheet sources, stacking, bubbles/radar/stock/surface/3D, logarithmic/date axes, arbitrary secondary category axes, per-point customization, full theme styles, and rich text are not admitted. Chart move/resize via property fields (not drag handles); plot/labels/fonts are approximate, not pixel-identical. Old binary XLS chart encoding and PDF chart output remain unsupported. Exact-source full CI and reference Microsoft Excel remain separate gates. No version or release change.

Reference: Microsoft Learn, "How to insert a chart into a spreadsheet document" and the ISO 29500-1 DrawingML Chart schema classes for ScatterChart, Scaling, ValueAxis and DataLabels (https://learn.microsoft.com/en-us/office/open-xml/spreadsheet/how-to-insert-a-chart-into-a-spreadsheet).

Final full local check 706/706, TypeScript/architecture and desktop build passed. Independent historical Office corpus passed. Real sandboxed Linux four-app smoke passed actual M34–M43 controls, chart creation and geometry, property changes via double-click, independent secondary axis and native XLSX/PPTX save/reopen. Exact-source three-platform CI remains required.
