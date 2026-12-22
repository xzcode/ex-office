# M21–M24 integrated interaction candidate

Base: M20 PR #28 candidate d44fb13e8773135054452798d93a94f689aa119b.
M20 core, Windows and Linux passed; macOS failed the selection pane multi-select assertion because Control-click is a contextual click on macOS. Use Meta-click on Darwin and Control-click on other platforms, preserving the two-object selection assertion. Extend the same PR for the owner's requested direct M24 completion.

## M21 — EX DOC
Native page context menu selects the clicked caret only if it is outside the existing selection. Reuses actual enabled character, paragraph and table commands. Supports insertion above/below/left/right, deletion and existing split-cell actions. Table Tab/Shift+Tab visits owning cells in document order; Tab at the last ordinary unmerged cell appends a row through the existing atomic command. Merged table growth remains guarded. Outside tables, the existing Tab input path remains available.

## M22 — EX XLS
A visible fill handle extends ordinary ranges downward or rightward with a preview border and one transaction on pointer release. Repeated seed cells retain style and shift formulas; one-dimensional arithmetic seeds with at least two numbers extend their numeric series. Protect occupied destinations, hidden rows/columns, merges, native tables and active filters; no silent overwrites. Limited to visible drag targets, LTR view, one axis and 100k cells. No date/text pattern inference or generalized four-direction/autoscroll filling. Cell and row/column context commands reuse existing native transactions. The fill smoke compares canonical ASTs, not redundant serialization parentheses.

## M23 — EX PPT
Selection-pane object lock/unlock is per-document editing-session state, not persisted native PPT/PPTX protection. Guard ordinary editing transactions, including content/geometry/deletion, group ancestor transforms and existing sibling-layer crossing/attached connectors. Global undo/redo and document-wide theme/size edits remain separate. Show locked selection indicators and suppress handles/nudges. Optional alignment-guide and 10-point grid snapping for top-level axis-aligned drag translations, with Alt to bypass; preserve relative selected geometry. Guides indicate actual snap coordinates. No claim of arbitrary rotated/nested guide snapping or persistent lock/visibility metadata.

## M24 — shared interaction
Common themed contextual menu with real command enabled state, viewport-clamped placement, keyboard traversal, Escape dismissal, outside click/resize dismissal and editor focus restoration. Writer, Sheets and Slides support Shift+F10. All 22 candidate locale catalogs receive new commands. This is targeted interaction polish rather than a comprehensive visual redesign.

## Verification
Full npm check 448/448; 13/13 focused including existing i18n cases. Typecheck, architecture, build passed. Final real four-app native smoke passed and covers Word table insertion/navigation/undo, Excel pointer-driven numeric and formula fill, context actions, PowerPoint lock/unlock and snap controls, and actual native XLSX/PPTX save and semantic reopen. Exact-source native CI required. No release, dependency, branding or version mutation.

Behavior references:
- https://support.microsoft.com/en-us/word/add-a-cell-row-or-column-to-a-table-in-word
- https://support.microsoft.com/en-us/excel/get-started/fill-data-automatically-in-worksheet-cells
- https://support.microsoft.com/en-us/powerpoint/use-the-selection-pane-to-manage-objects-in-documents
