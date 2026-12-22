# M17–M19 integrated everyday Office candidate

Base: accepted M16 PR #26, merge f7a0b5bc977687fa3c01e6426555cf6471aa5b51 (core and Windows/macOS/Linux CI 50977607051). This candidate groups the remaining everyday spreadsheet, presentation and shared interaction work at the owner's request. The broad milestone names do not imply complete Microsoft Office feature or file-format parity.

## M17 — EX XLS
- Atomic worksheet duplication, preserving supported cell content, styles and view metadata, retargeting explicit self-references and remapping native table IDs/names and filter references.
- Paste special: typed values (formula results must match the current revision) or supported cell-level formats. The explicit workflow operates on the last copied range in the same workbook; it does not claim arbitrary external clipboard paste. Merged and filtered range protection remains in force.
- Numeric series with explicit positive, negative or fractional step for a single row/column, preserving destination formats; no generalized date/text pattern inference.
- Fill-down/right shortcuts and keyboard worksheet-tab navigation. Ordinary XLS/XLSX worksheet copies are native; native table duplication is XLSX-only.

## M18 — EX PPT
- Hidden slide model, native PPTX show attribute and source-preserving visibility edit. Hidden slides remain editable but are skipped during slideshow; starting from a hidden current slide selects the next visible slide, wrapping to the first visible if necessary. All-hidden playback is blocked.
- Beginning/current-slide playback, F5/Shift+F5, keyboard thumbnail navigation and hidden-slide indication. Legacy PPT hidden-slide editing is not supported.
- 16:9, 4:3 and portrait 3:4 size presets. Explicit size-only confirmation; existing object geometry is not scaled automatically.

## M19 — shared editor interaction
- Collapsible ribbon with Ctrl/Meta+F1, command search opening a collapsed ribbon, dense groups automatically arranged across two rows, visible keyboard focus and improved selected/disabled states, sheet tab and slide thumbnail navigation.
- 22 candidate locale catalogs updated. This is a targeted usability refinement, not a full visual redesign.

## Verification
- Typecheck, architecture and full npm check: 439/439 tests passed (including six new focused tests).
- Desktop build and real sandboxed four-application UI smoke passed, including actual host-owned XLSX/PPTX saves and independent semantic reopen.
- Independent openpyxl/python-pptx source and readback passed, checking copied worksheets, formulas and caches, series, pasted value/style, hidden flags, size/geometry and byte-exact unrelated PPTX parts. The initial openpyxl fixture lacked the required explicit font size; corrected the fixture without relaxing the existing parser.
- Packaged preview verifier and independent interoperability chain include the new workflows.

Exact-source Windows/macOS/Linux packaging and core CI are required before merging. Existing M14 performance/production readiness gates remain separate. No release, version, dependency or brand change.
