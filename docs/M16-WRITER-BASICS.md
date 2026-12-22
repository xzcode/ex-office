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

## M16.2 — direct underline variants and range paragraph metrics (2026-12-21 candidate)

Baseline: PR #23 exact-source CI 48707013167 passed verify and all three native platform jobs; merged as bf44600b32e07fe0a0dd28af7107185e411b2aea.

- Add native direct Writer run double, dotted, dashed and wave underline, retaining the ordinary boolean single/none representation and the original DOCX w:u values. The modern-only ribbon selector supports selected text and pending caret formatting. Reapplying single/none removes the extended property; rich clipboard, clear formatting, undo and native original-source roundtrip retain the intended run boundaries. Extended underlines are not enabled for binary DOC, named styles or non-Writer models. Underline color and other OOXML underline variants remain outside this candidate.
- Chromium displays the underline variants; the estimated canvas draws bounded corresponding decorations. Exact reference Word glyph positioning, decoration offsets and visual fidelity are not claimed.
- Enable the existing character-spacing and kerning-threshold fields at a collapsed native-page caret. Existing legacy controls stay disabled.
- Existing paragraph metric fields (indent, right/first-line indent, before/after spacing and exact line height) now apply to the selected paragraph range in one undo transaction, excluding a following paragraph at offset zero. Field validation preserves whole-twip input and source-format controls. No new legacy capability is claimed.
- Add all six underline choices to all 22 candidate catalogs; human terminology review remains a release gate.

Verification: nine focused M16.1/M16.2 model/roundtrip/clipboard tests passed; typecheck, architecture and desktop build passed. First full run was 413/414: missing pinned font bytes on the fresh workspace. After setup:fonts verified all eight files and both licenses, the four-case PDF policy test passed. Existing packaged native smoke now includes double/wave/none caret input and three undos; that new native UI workflow has not yet been executed. Exact candidate CI is required before merge. M16.3 image wrap and M16.4 style authoring remain open, followed by M17 XLS, M18 PPT, M19 interaction polish. No version, brand, dependency or published release mutation.

## M16.3 — caret page breaks and bounded picture layout (2026-12-21 candidate)

PR #24's initial exact-source verify job passed; all three packaged desktop jobs failed in the existing M10 strike-through smoke because it read the old CSS shorthand, not the computed decoration line. The new underline/caret check had already passed. Fix that assertion to check computed text-decoration-line, retaining the original behavior requirement. Extend the same native smoke to verify combined wavy underline and solid strike-through, page-break navigation and actual image insertion/layout controls.

- Page break now works at the active caret or selected body-text range through the ribbon or Ctrl/Cmd+Enter. It splits at grapheme-safe boundaries, preserves both surviving paragraphs' styles and unaffected run identities, places the caret on the following page, and commits one undoable edit. The model uses the existing native page-break block for both DOCX and DOC. Cell page breaks, splits involving source-only bookmark/unresolved-style metadata and replacement of an embedded workbook preview remain blocked.
- Move an existing ordinary inline image to its own centered body paragraph. Exact image bytes, image-run identity, surrounding text/run formatting, and untouched source package parts remain intact. Reject numbered or page-break-before paragraphs, table cells, embedded workbook previews and source-only paragraph metadata. This is an isolated inline-picture paragraph, NOT a floating anchor, square/tight/through wrapping or free positioning.
- Split the previously three-row picture ribbon group into two two-row groups so the group title cannot cover the bottom controls. All 22 candidate locale catalogs receive new controls; human review remains required.
- Focused model/format/i18n tests: 23/23, typecheck, architecture and build passed. Final actual local sandboxed four-app smoke passed after the strike fix, caret page-break addition, and the picture-ribbon regrouping. The same test uses the real file chooser, inserts an inline PNG, clicks the own-paragraph control, checks the three paragraphs and centered picture, then undoes all three edits. Exact-source three-platform CI remains the merge gate. No dependency, brand, version or release change.

Remaining M16 work: genuine floating anchor/wrap layout and named style authoring require additional format/layout profile work. M17–M19 remain open.

## M16.4 — native custom styles (2026-12-22 candidate)

PR #24 passed exact-source core and Windows, macOS and Linux packaging/verification in CI 50752975301 and merged as c357bd8aa02d1ffcd94416a26cccc0b084689127. This candidate extends that accepted baseline.

- Create a reusable named paragraph or character style from the first selected text run and paragraph (or the run at a collapsed caret). Capture the supported font, color, single underline, spacing/kerning, language and paragraph layout properties; use Word's relative named-style bold/italic toggles. A character style does not capture paragraph properties. Direct-only decorations, list definitions and complex inheritance editing remain out of scope. Creating a style is a single undoable registry edit, not a change to the selected text.
- Add the localized Create Style dialog and existing-style dropdowns to the native Writer ribbon even in initially style-less documents. The new definition can be applied through existing paragraph/character commands, preserving direct overrides unless explicitly cleared. Imported styles are not renamed or deleted. New custom style IDs are bounded EX-authored identifiers; reject duplicate names, unsupported properties and collisions with opaque source definitions. Legacy DOC style creation stays disabled.
- Write a native DOCX styles part and relationship/override for fresh style-less files when needed, including document defaults. On an existing source, append only the newly authored style definitions to the styles part and any existing styles-with-effects part; preserve all pre-existing definitions, unsupported opaque nodes, themes, numbering and unrelated parts. Do not rewrite the style part on an ordinary edit. Validate reopened definitions/defaults and native main XML. Existing source style definitions and defaults stay immutable.
- Fix stale selection offsets after undo/redo shortening a paragraph: validate the active range before synchronizing ribbon controls, allowing the normal page refresh to recover the caret. The native smoke now confirms the editor remains present after undo, not an empty-query false positive.

Verification: five new style creation/roundtrip/negative tests and 26 existing DOCX, style, M10 and i18n regression tests passed. Independent python-docx reads the new native paragraph and character styles in an actual external producer package, verifies their font/underline and applied references, and checks that unrelated parts are byte exact. Typecheck, architecture, desktop build and final sandboxed four-app smoke passed, including real create/apply/clear/undo. The initial stale-range failure was fixed and the full native smoke re-ran successfully. Exact-source three-platform CI remains required. No dependency/version/brand or published release changes.

Still open: genuine floating-anchor square/tight text wrapping/free positioning, editing/removal of already source-owned custom styles, and exact Word layout parity. The completed M16.3 picture action is a native isolated inline paragraph, not floating wrap. Do not mark the entire M16 complete solely on the bounded style authoring candidate.

### M16.4 save compatibility follow-up

The initial full suite was 424/425: the new default-style immutability check inadvertently blocked the established still-live fresh model / minimal DOCX save-and-undo case. Restrict that check to source packages that actually have a style profile, retaining the previous direct default materialization path for style-less packages. If the first custom style is added after a minimal save, materialize the existing live model defaults in the new styles part and verify them on reopen. Added a dedicated after-save native style test. All 19 targeted range/style tests (including the original failing case and all six new style tests) passed. Final exact-source CI remains required.

## M16 custom style management follow-up

PR #25 passed core (426/426), Windows and Linux. The macOS DMG create job initially failed with hdiutil Resource busy; the failed-job retry succeeded without reducing packaging checks. All required jobs of run 50969406845 passed and the accepted source merged as ab9a03c39b78eff59e557cb065dde0cad024d62d.

- Add rename, update from the selected text/paragraph, and delete unused verified EX custom style definitions. Existing style identity/type remain stable; current references automatically see updates. Refuse deletion while referenced by a paragraph, character run, table, story, default or dependent style.
- Reconstruct a managed-style capability on native import only if the definition exactly matches the bounded EX-authored XML structure (namespace-aware, attribute order independent), including its corresponding styles-with-effects definition when present. Protect candidates referenced by other source-owned/opaque auxiliary XML. A matching ID prefix alone never grants permission to mutate imported source definitions.
- Native save replaces or removes only the verified custom definitions in both styles parts, preserving unrelated definitions and package content. Ordinary source edits still retain original style part bytes. Changes use validated, undoable style registry transactions, with the same native save verifier and readback as creation.
- Localized Manage Styles dialog supports rename, update and unused deletion; in-use deletion is disabled. All 22 candidate locales updated.

Verification: 29/29 focused model/range/style/i18n cases passed, including creation, reopen, rename/update/delete, opaque reference and prefix-spoof guards. Independent python-docx original-format test verifies renamed/applied style, updated font size and removal of an unused style in both native style parts; unrelated parts remain byte exact. Typecheck, architecture, desktop build and real sandboxed four-app UI smoke passed, including creation, rename/update/delete and undo. Exact candidate CI remains required. No version or release change.
