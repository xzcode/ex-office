# M7 integrated development-preview exit — 2026-11-30

Candidate: `0.1.0-dev.5`. Base: `966dbdd705f95060cc03c49fbf9e00d208afc57d` (M7.8 C/M7.9 C merged). This report records the bounded development scope and local evidence. Exact-source CI, merge and tag/installation acceptance are separate gates. The last published preview remains dev.4 until a new release is actually published.

## Delivered scope

| Batch | Bounded delivery |
|---|---|
| M7.1–M7.3 | XLSX rich strings/named styles and chart range transactions; Word section running stories; PPTX merged tables and cell formatting. |
| M7.4–M7.5 | Incremental calculation, pagination reuse, bounded thumbnails, independent native windows (optional tabs), titlebar drag, resizable panels, associations, native preview distribution. |
| M7.6–M7.7 | Source-preserving compatibility editor, direct Word run decoration, unresolved paragraph style references, implicit page/list geometry, bookmarks, inert embedded workbook previews. |
| M7.8–M7.9 | XLSX/BIFF8 borders including diagonals, direct rich table text selection and structural editing, guarded rich merges. Previous exact-source PRs merged after CI. |
| M7.10 | Integrated producer DOCX: shared stock VML picture template, zero-percent hints, numbered paragraphs with implicit geometry, blank running stories with implicit margins, fixed tables with indent, uniform cell margins and independent grid/preferred widths, implicit border size, native picture lock and zero drawing IDs; preview-only scaling of oversized embedded workbook images. Existing unsupported or active profiles remain protected. |
| M7.11 | Candidate version synchronized across workspace/lock and audited dependency inventory. Local full regression and targeted real Electron verification completed; candidate three-platform CI and preview tag release workflow required. |

## Validation

- `npm run check`: 338/338 core tests, zero failures or skips; TypeScript and architecture passed.
- `npm run test:interop`: all 18 independent test scripts passed, including python-docx, openpyxl, xlrd, python-pptx, olefile and Antiword. No reference Microsoft Office claim.
- `npm run audit:licenses`: 79 locked npm packages, 29 installed notice files, passed. No new third-party dependencies.
- `npm run build`: passed. `npm run release:readiness`: report generated, `formalReleaseReady: false`.
- Linux x64, Node 24.21.0, sandboxed Electron: product workflow 6/6, dirty-window quit 2/2, calculation and thumbnail workflow 3/3, integrated producer DOCX 3/3. On an isolated redacted structural reproduction, actual page-mode open, body/table edit, save/reopen, every unrelated OPC part byte-identical, embedded workbook anchors unchanged. Original private document was inspected structurally, not subjected to this native end-to-end edit. Neither private bytes nor the derived reproduction are committed. Public independently authored synthetic tests exercise the same supported producer profiles and fail-closed cases.
- Focused producer/image regression: 9/9, after fixing embedded preview scaling. Source geometry remains unchanged.
- Host-specific diagnostic benchmarks (median, not QA-05 certification): 20,000 rows/200 formulas calculation 66.67 ms; format + undo 188.51 ms; history 21,173 bytes vs 1,029,613 bytes full model JSON; XLSX 12,001 cells open 1,113.19 ms, save 6,179.24 ms; PPTX 30 slides/300 shapes open 410 ms. Desktop test rendered four thumbnails, one redraw after one edit, four at tail. Full RSS/cold launch/physical UI performance targets are not certified.

## Remaining gates

The candidate does not establish complete Word/Excel/PowerPoint fidelity. The existing release gate file and feature matrix remain authoritative. Arbitrary active OLE/VML, unsupported legacy DOC/PPT table profiles, advanced formats and reference Office equivalence remain excluded. The layout uses estimated page/list geometry and grid widths and may scale inert previews. Nonblank running stories with omitted margins, conflicting cell geometry and unknown templates fail safely. A user-requested geometry edit may explicitly normalize preferred widths or materialize a missing border size. Physical IME/printing, language human review, publisher trust/signing and comprehensive QA-05 performance remain open. Cross-platform acceptance must identify the exact candidate SHA; published tags/assets may never be replaced. Only the development-preview release workflow is appropriate.

## Candidate promotion

1. Require green verify and Windows/macOS/Linux package and installed smoke on the exact proposed source.
2. Merge only the verified head; tag the matching `0.1.0-dev.5` source as a development preview when ready.
3. The existing tag workflow creates an unpublished draft with native packages and checksums, not a formal release. Publish only after inspecting that exact draft and its acceptance evidence.
