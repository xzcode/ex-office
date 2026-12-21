# M16 — everyday Word editing follow-up

Base: PR #22 passed the exact four-job core/Windows/macOS/Linux CI matrix (48699592501) and merged as 1be32af91d8ce9c0936cca967fd5832c98004e60. Resume everyday editing coverage instead of treating performance tuning as the only outstanding work.

## M16.1 — caret formatting and superscript/subscript

Reference behavior: Microsoft Support [Format text as superscript or subscript in Word](https://support.microsoft.com/en-gb/word/format-text-as-superscript-or-subscript-in-word), and [Keyboard shortcuts in Word](https://support.microsoft.com/en-us/accessibility/word/keyboard-shortcuts-in-word).

- In the default native page editor, font family, size, color, bold, italic, underline and the supported direct decoration controls can be staged at a collapsed caret. No document edit/history entry is created by staging. Subsequent typed text and plain-text replacement receive the selected direct formatting, not adjacent existing text. The pending style follows successful insertion and paragraph breaks; cursor movement, changing selection, rich paste and incompatible revision changes invalidate the pending state. Rich clipboard content retains its own formatting. Existing selected-text formatting remains available.
- Retain direct character style and run identity where safe; repeated insertion into the same styled run does not create one run per character. New style application and text insertion form one undoable transaction. All schema and source-format checks still apply.
- Add mutually exclusive superscript/subscript ribbon toggles (click again to return to baseline), and Ctrl/Cmd+Shift+Plus/Minus shortcuts. Native DOCX reads and writes w:vertAlign (baseline/superscript/subscript); original characters and source font size remain unchanged. Character formatting clear, internal rich copy/paste, native browser page projection and fallback canvas use the same model property. The local preview uses approximate 65% script size and a bounded relative ink offset; it does not assert exact Word typography.
- Keep the property restricted to direct Writer run styling. Unsupported binary DOC script formatting is not silently converted. DOCX and internal OEX support these toggles; older DOC keeps them disabled. The pending-caret interaction is implemented for the default page editor, not the alternative continuous-text editor. Named style definition editing and arbitrary baseline offsets remain out of scope.
- Add labels to all 22 candidate locale catalogs. Native window tests verify staging without mutation, bold/18pt input, mutually exclusive script toggles, normal baseline restoration and undo of the four actual insertions.

## Verification

Targeted model/format/layout/locale regression passed 19/19. Independent python-docx fixture verifies imported subscript and superscript and native baseline restoration, preserving non-main source parts. Typecheck, architecture and build passed; actual sandboxed Linux four-app smoke passed the new caret workflow and the existing Writer, XLS, PPT and independent-process regressions. The same caret workflow is included in packaged preview verification.

Exact-source cross-platform CI remains the merge gate. No version, release, brand or dependency change.

## Next basics

M16 remains open: expanded underline/character formatting, paragraph editing convenience and native layout workflows (including image wrap and style authoring where safe). Continue M17 EX XLS and M18 EX PPT everyday feature coverage after the bounded Writer batches. Do not equate this batch with complete Microsoft Office parity.
