# M54.2–M54.4 — editor-specific workbench polish

2026-12-30. This follows the shared workbench candidate in
[M54-SHARED-WORKBENCH.md](M54-SHARED-WORKBENCH.md) and is integrated with
M55 lifecycle and defect work. The implementation retains the original
editor models, commands, format adapters and sandboxed desktop runtime.

## Requirements and scope

| Area | Existing requirement scope |
| --- | --- |
| Shared interaction | UI-01, keyboard access and stable editor state |
| EX Doc | WRT-02/WRT-03, paragraph formatting and document navigation |
| EX Xls | SHT-02, cell editing and worksheet navigation |
| EX PPT | SLD-02, page navigation and scene interaction |
| Localization | I18N-02/I18N-05, packaged labels and keyboard semantics |

These changes do not introduce another editing engine, a document schema
migration, a new file format profile or an Office compatibility percentage.

## M54.2 — EX Doc

- Add a searchable paragraph-style gallery using the document's actual
  named paragraph styles. Each page contains at most 24 entries, with
  compact font-family, size, weight, italic and underline previews.
- Keep the original multi-paragraph range while the gallery is open.
  Applying a style uses the existing paragraph-style transaction and its
  revision checks; direct-format reset remains an explicit choice.
- Cancel restores the original selection without changing the document.
  Existing style-creation controls remain accessible from the gallery.
- Detect mixed paragraph-style selections instead of reporting the style
  of only one paragraph as the style of the complete selection.
- Provide keyboard movement within the gallery, including RTL horizontal
  navigation, and explicit Pages/Outline navigation tabs.
- Reuse page thumbnail buttons and outline items while editing. Repaint
  thumbnail content when its projected page changes; retain focusable
  navigation nodes and update heading text in place.
- Provide arrow/Home/End movement in page and heading lists, with one
  keyboard tab stop and activation through the existing page/range logic.

The gallery does not synthesize fake default styles. An empty document
style catalog stays empty until styles are created or imported. Preview
font sizes are bounded for the gallery and are not a reference pagination
render. Named-style authoring remains outside the guarded legacy DOC UI.

## M54.3 — EX Xls

- Use a multiline-capable formula bar with a one-row collapsed view and
  four-row expanded view. Expanding preserves the draft and text selection
  and does not itself commit a cell edit or replace the input element.
- Add explicit accept/cancel controls using the existing edit transaction
  path, validation rules, spill/protection checks and composition guards.
- Support Alt+Enter formula-line insertion and transfer draft ownership
  from the single-line in-cell editor when multiline editing is required.
  Re-entering a multiline value uses the formula bar.
- Preserve each worksheet's selected cell/range anchor and scroll position
  while switching sheets. Re-clicking the active worksheet is a no-op.
- Keep Add and an all-worksheets picker reachable when tabs overflow.
  Retain tab keyboard navigation and add Control+PageUp/PageDown switching.
- Preserve formula expansion as document view state across UI refreshes;
  the all-sheets picker uses actual worksheet IDs and names.

Worksheet viewport memories and formula expansion are UI session state.
They are not serialized as new native XLS/XLSX view settings. Cell values,
formula sources and calculated caches continue through the native adapters.

## M54.4 — EX PPT

- Re-select the active slide without rebuilding its scene or clearing its
  object selection. Preserve existing keyed, lazily rendered thumbnails.
- Route thumbnail duplicate/Delete and navigation keys to page operations;
  thumbnail focus no longer sends object clipboard/shortcut operations to
  a previously selected shape. Add keyboard and pointer page context menus.
- Use one thumbnail tab stop and reveal the selected page within the rail.
  Context actions reuse existing insert, duplicate, delete, reorder,
  hide/unhide and presentation controls and their transaction guards.
- Add before/after drag indicators and reject reorder delivery after a
  document or revision change. Scale the complete preview to the rail's
  actual width instead of cropping a fixed-width preview.
- Add a zoom slider, percentage display and fit-state feedback. Coalesce
  slider repaint work by animation frame; view-only zoom retains the
  scene and does not dirty the saved presentation.

## Local evidence at this documentation checkpoint

- TypeScript, architecture and combined build passed before isolated native runs.
- EX Doc isolated sandboxed native acceptance passed: real styled DOCX,
  mixed selection, gallery search/cancel/apply, undo/redo, keyboard page and
  heading navigation, stable nodes, native Save As and source preservation.
- EX Xls focused native workflow passed once: per-sheet views, 16-sheet
  overflow, expanded drafts, cancellation, formula sources/caches and XLSX
  save. Final unchanged M31/M32 completion/argument, original native save/readback,
  and the refreshed multiline F2 regression also passed on the final build.
- EX PPT isolated sandboxed native acceptance passed with exit code 0:
  eight-slide navigation/reorder, stale drag rejection, page-owned commands,
  narrow previews, zoom, native PPTX content/order and actual UI reopen.
- Native helpers: `scripts/m54-writer-check.mjs`,
  `scripts/m54-sheets-check.mjs`, `scripts/m54-slides-check.mjs`;
  unified runner: `scripts/smoke-m55-editors.mjs`.

Three new formula/worksheet labels have entries in all 22 UI catalogs;
other new controls reuse existing labels. Catalog coverage is not human
translation review. Final full local regression passed 996/996 with zero failures/skips. Exact-source
three-platform packaging/installation, reference Office interaction/layout and physical
IME/accessibility acceptance remain separate gates. No public release or
application version change is claimed by this document.
