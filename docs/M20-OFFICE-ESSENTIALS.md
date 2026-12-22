# M20 — Everyday Office interaction essentials

Base: M17–M19 PR #27, accepted core and Windows/macOS/Linux CI 50985055349, merged as 022c08fb82b42a6b46d1c713d1acc56986d8aca4.

The owner requested continued Microsoft Office-inspired UX and basic functionality. This is a bounded increment, not a full Office parity or production-readiness claim.

## EX DOC — copy/apply text format
- Capture the first selected text run's resolved visual format (font, size, color, bold/italic/underline; supported DOCX font slots, spacing, kerning, strike, highlight, shading, script and underline variant). Absent bold/italic/underline and supported extended decorations are explicitly reset; target language, paragraph alignment, text, embedded objects and named style association remain unchanged.
- Home ribbon has separate Copy text format and Apply text format controls, with Ctrl/Meta+Alt+C/V. The copy is per-document view state, does not affect history or file bytes, and can be reused for multiple nonempty selections. Apply uses the existing grapheme-safe range transaction and undo. Legacy DOC captures only its supported common format subset.
- Does not copy arbitrary paragraph layout, tables/graphics, or implement Word's drag-paint cursor.

## EX XLS — AutoSum
- Home ribbon and Alt+= (Meta+= where applicable) suggest a native SUM expression for a single empty cell adjacent to contiguous number/formula cells above, otherwise to the left. Stop at text/blank boundaries. Preview in the actual cell editor and formula bar, mark referenced visible cells, Enter commits, Escape cancels, normal undo/redo and regional formula mode apply.
- Refuse nonempty, merged or hidden targets, merged/hidden source cells, active filters and out-of-budget ranges. Never silently overwrite a value. No generalized multi-column aggregate inference or SUBTOTAL claim.

## EX PPT — selection pane
- View ribbon and inspector selection tab list actual objects from front to back, with type and text excerpt, canvas-synchronized selection, Ctrl/Meta/Shift-click toggling, keyboard list focus navigation, forward/backward layer actions, and group enter/exit within the current sibling scope.
- Stable list rows preserve keyboard focus and scroll during selection changes. Existing validated layer transactions preserve native save and undo. No new persistent object-name, hide/lock or animation model.
- All 22 candidate UI catalogs updated; manual language review remains a separate gate.

Microsoft Support interaction references (behavior only; no copied artwork/code):
- https://support.microsoft.com/en-gb/word/use-the-format-painter
- https://support.microsoft.com/en-gb/excel/use-autosum-to-sum-numbers-in-excel
- https://support.microsoft.com/en-us/powerpoint/use-the-selection-pane-to-manage-objects-in-documents

## Verification
- Four new model/native format tests plus eight existing i18n tests passed (12/12). Native DOC/DOCX format transfer and XLS/XLSX SUM readback are covered.
- Full npm check passed 443/443 (zero failures); typecheck, architecture and build passed. Real sandboxed four-app smoke passed including copy/apply/undo, object-pane selection, multi-selection, layer reorder/undo, keyboard focus, AutoSum reference highlight, preview/cancel/commit/undo/redo and actual native XLSX/PPTX save/reopen. Packaged preview gate now exercises the same workflows.
- Exact-source three-platform CI remains required. No dependency, branding, version or release mutation.
