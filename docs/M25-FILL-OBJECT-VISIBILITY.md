# M25 — Four-direction fill and native presentation-object visibility

Base: M20–M24 PR #28, accepted exact-source core and Windows/macOS/Linux CI 50992799643, merge 7f6000d5c662016b18de98be95b3c4a8b01f3ebc.

## EX XLS
- Extend the existing bounded fill handle in all four directions. Signed seed offsets extend arithmetic sequences backwards; modulo-normalized seed repetition preserves formatting and shifts mixed/relative formula references correctly.
- Occupied destination cells require explicit confirmation of the overwrite. The validated command is revision-bound; cancel performs no model edit, confirm commits one undoable transaction. The operation remains limited to one axis, 100k cells, ordinary unmerged unfiltered cells, visible drag targets and LTR views. Hidden rows/columns and native table ranges are protected. Cross-viewport autoscroll is not implemented.

## EX PPT
- Selection pane hide/show operates on actual objects and groups, persisted using native DrawingML p:cNvPr hidden="1". Preserve object text, geometry, references, source-owned metadata and resources. Visibility-only save changes the corresponding source XML flags and retains unrelated package members and native relationships.
- Hidden objects remain in the selection pane, but do not render or receive canvas hit tests. Shared scene projection is used for editing, thumbnails, presentation and PDF; hidden subtrees are omitted from visible enumeration. Existing session locks protect visibility changes (including ancestors of locked children).
- Object visibility supports PPTX, not legacy binary PPT. Object locks remain editing-session state; no persistent-lock claim.

## Verification
- Focused format/model/i18n suite 23/23, full npm check 452/452, typecheck, architecture and desktop build passed.
- Independent python-pptx fixture confirms the visibility flag, text content and byte-exact unrelated source parts; the changed slide XML differs only by the native attribute after XML normalization.
- Final sandboxed four-app native smoke passed, including hide/show/undo, reverse pointer fill, overwrite confirmation/cancellation and undo/redo, and actual native XLSX/PPTX save and semantic reopen. An initial fixture attempted a drag beyond the visible viewport and timed out; the corrected fixture exercises occupied targets within the visible range.
- Exact-source core and three-platform CI remain required. No dependency, version, branding or published release change.

References: Microsoft Support Selection pane and Excel fill-handle overwrite confirmation; ECMA-376 nonvisual drawing properties hidden attribute.
