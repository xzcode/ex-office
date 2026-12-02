# M8 — Editable-first Office import

## Product decision

A failure of the exact native round-trip profile is not, by itself, a reason to prevent editing. File-format validation, editable content, original-file preservation, and visual fidelity are separate concerns. Do not respond to ordinary producer variations by only expanding a whole-document whitelist.

For supported modern OPC documents, the open path now tries exact native editing first. When the exact semantic profile fails, bounded recovery may construct a normal editable DOCX, XLSX, or PPTX model and expose it directly in the regular workspace. The original-view action retains access to the previous preview and source-preserving limited editing path when eligible. The original source is never overwritten by a recovered model.

## Implemented

- `packages/ooxml/src/office-recovery.ts`: verified, bounded OOXML projection; common paragraph, table, image, slide, cell, style and formula import. The result must validate, serialize through the existing native writer, and reopen before it is offered as an editable copy.
- A bound foreign `mc:Ignorable` root declaration alone does not cause strict-profile failure. Actual unsupported markup is not silently admitted into original-file saves.
- XLSX: shared/inline text, numbers, booleans, errors, rich runs, common cell formatting, column/row geometry, basic views and merges, and supported formulas. Unsupported formulas use cached constants or literal expression text. Sheet visibility and conflicts can be simplified in a recovered copy.
- DOCX: body text, common font properties, displayed hyperlink text, tables and local raster images, and basic page geometry. Some list, section, style inheritance, floating-object and merge behavior is approximate.
- PPTX: slide dimensions, text, common shape geometry, basic placeholder geometry, tables, raster images and supported grouped shapes. Effects, masters/themes, animations and complex objects are not a faithful reconstruction.
- User-facing editable-copy banner with approximation indicators, original-view choice, undo/redo, and forced first Save As. Counts describe detected approximations, not an exhaustive accounting of every lost property.
- Desktop IPC requires the original authorized source capability for the first copy save, forbids original-path replacement (including hardlinks), and independently verifies new native output. After that successful save, the new file becomes the ordinary native baseline and subsequent saves operate normally.
- Five new catalog messages across all 22 candidate locales.

## Protection and remaining work

Recovery only operates on bounded, eligible modern Transitional DOCX/XLSX/PPTX packages. Macros, signatures, explicit document protection, non-hyperlink external relationships, invalid package containers, and input/output budget failures are not a bypass route. Hyperlinks are never activated during projection. Untrusted source markup is not placed into the renderer. Unsupported objects, complex effects, formula dependencies, formatting, visibility and advanced structures may be simplified or omitted in the **new** file. Original files remain unchanged.

This is a first general editable-import architecture, not full Office fidelity or universal six-format editing. Broaden direct original-preserving editing, legacy DOC/XLS/PPT import, layout and advanced feature coverage, and diagnostics without making ordinary editing depend on an exhaustive list of producer variations. Retain format-combination and independent producer tests rather than requiring users to submit every document. Existing formal release gates are unchanged.

## Verification (2026-11-30)

- Exact candidate local check: 342/342 tests, typecheck and architecture check; dependency-license audit passed.
- Independent interoperability: 19/19 scripts passed before final whitespace-prefix correction; final regression includes a multi-prefix declaration fixture.
- Independent generated workbook: three worksheets, 1,470 cells, common styles/number format; edit and independent readback. Independently generated Word text/table/image and three-slide PPT text/shape positions/table/image also passed. No user document or private content is committed.
- Sandbox-enabled Linux Electron targeted smoke: all three formats opened in normal edit workspaces; original view accessible; overwrite attempt refused; original bytes unchanged; first copy save, second native save and native reopen passed. This smoke preceded the final declaration-only whitespace correction.
- User's reported workbook was structurally inspected; exact user-file end-to-end editing and the screenshot-only presentation are not certified.
- Cross-platform candidate CI and subsequent package/release verification remain required. Published dev.5 is unchanged.


## 2026-11-30 — dev.6 published compatibility preview

[v0.1.0-dev.6](https://github.com/xzcode/office-ex/releases/tag/v0.1.0-dev.6) was published at 2026-11-30T13:09:24Z as a non-draft development prerelease (release ID 463387235). The immutable release tag identifies `d0e3df9b00f3387f610ac73fe89b2b60f44c3194`, tree `6ea3a63b273ee0d58dc580d707e1aebb422f17ac`. Exact master [CI 46422891006](https://github.com/xzcode/office-ex/actions/runs/46422891006) passed 352/352 core tests, 20 independent interoperability scripts, license audit and all three native package/installation jobs. [Publication 46422997562](https://github.com/xzcode/office-ex/actions/runs/46422997562) completed successfully from the exact source artifacts (Windows 15380420466, Linux 15379828247, macOS 15379669641). All 20 public assets were verified against the assembled checksums and uploaded sizes/digests. The earlier failed macOS verification candidate was not published. The bounded retry change does not waive disk-image verification, and the succeeding native CI establishes the actual installation gate for this preview. No previous release tag or asset was modified.

M8's delivered scope is modern editable-first import, eligible original-preserving text/value edits, append-only common cell formatting, supported direct A1 formula recalculation including cross-sheet caches, and mapped existing Word/PPT run edits. Broader formatting/structure edits can use a separate editable copy with explicit fidelity limits. This is a shipped development milestone, not universal original-format editing: legacy DOC/XLS/PPT breadth, shared/array/unsupported formula dependency graphs, advanced layout and structures, private original end-to-end acceptance, physical IME/printing, human localization review, publisher trust and reference Office fidelity remain open. Formal production release gates have not been waived.

[Checksums](https://github.com/xzcode/office-ex/releases/download/v0.1.0-dev.6/SHA256SUMS) · [Release evidence](https://github.com/xzcode/office-ex/releases/download/v0.1.0-dev.6/preview-release-evidence.json).
