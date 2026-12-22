# M26–M29 — Integrated everyday editor interaction

Base: M25 PR #29 accepted core and Windows/macOS/Linux CI 50996031104, merged as 880ba29716abe73ee8a090396c6c314f98269588.

## M26 — EX DOC
- Native page column grips drag internal boundaries of ordinary unmerged tables. A guide previews the boundary; release applies one validated resize transaction, preserves the total table width and adjacent cell content, and supports undo. Cancel/stale revision does not commit. Existing width, padding and embedded-picture constraints remain in force. Native preferred-width and merged-cell tables do not expose the new drag grip.
- Single-use visual character format brush captures the selected text's effective format. Drag a target selection to apply the existing range-format command; Escape cancels. Corrected pointer hit testing on the transparent native input bridge. Existing explicit copy/apply remains available. Context menu selects the current paragraph.

## M27 — EX XLS
- Fill handle uses bounded viewport-edge autoscroll (pointer dwell, requestAnimationFrame, axis locked at first extension), maintains signed seed offsets and existing formula/series/overwrite safeguards. Escape, stale revision or lost capture cancels. Supports ordinary LTR one-axis fills; not arbitrary two-axis, filtered, hidden, merged or table-range fills.
- Hide/unhide selected rows and columns through header menus or Layout ribbon, retaining cell values and stored dimensions. Explicit address ranges can restore hidden dimensions; normal keyboard movement skips hidden dimensions. Sparse unhide and native bounds prevent dense full-grid allocation. Refuse hiding every row or column.

## M28 — EX PPT
- Stable-ID object names in the shared model, independent of geometry and order. Native PPTX p:cNvPr name, and binary PPT OfficeArt wzName (0x0380, bounded null-terminated UTF-16 complex property). Import retains represented source names. Native rename-only PPTX save edits the name attribute without replacing other source parts.
- Rename via selection pane, F2, or double-click of an ordinary object; drag a single object among siblings in the selection pane to change actual layer order in one validated, undoable command. Locked/cross-group movements remain guarded. Object lock state remains session-only.

## M29 — shared interaction
- Real enabled commands supply contextual icons, checked states, keyboard shortcuts and a compact bold/italic/underline toolbar in text/grid menus; keyboard traversal, focus recovery, viewport clamping and outside-scroll dismissal. All 22 candidate locales updated.
- Scope is targeted interaction enhancement, not a full Microsoft Office visual or feature parity claim.

## Verification
- Full npm check 457/457 (five new focused model/native cases), typecheck, architecture and build passed. Existing native graphics fixture now verifies the preserved native object name in addition to all prior shape fields. 
- Independent python-pptx verifies Unicode object renaming and unchanged text; after XML normalization only the intended name attribute differs and unrelated package members remain byte exact. Native PPT/PPTX model roundtrip and XLS/XLSX dimension visibility roundtrip covered by tests.
- Initial native brush test exposed the transparent input bridge intercepting the pointer; fixed. Initial combined autoscroll test exposed cross-axis drift during existing left fills; fixed with axis-lock and dwell. Isolated native Writer and full Sheets workflows passed after fixes. Final combined sandboxed four-app desktop verification passed, including actual XLSX/PPTX save and semantic reopen. Exact-source three-platform CI is required before merge.
- No dependency, brand, version or release change.

Native name specification: Microsoft [MS-ODRAW] 2.3.4.1–2.3.4.2 (wzName), 2.2.7 (FOPTE complex data).
