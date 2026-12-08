# M10 — EX DOC daily editing and layout

M9 is accepted: PR #17 passed the core and Windows/macOS/Linux native CI gates (run 47980188315) and merged at 695a6641a98d517268159bab5f99a4e2ad4f51cc. M10 extends the existing Word-style page and text editors without changing application identities, dependencies, version numbers or historical releases.

Reference behavior: [Microsoft Word — Change the capitalization or case of text](https://support.microsoft.com/en-au/word/change-the-capitalization-or-case-of-text) and [Keyboard shortcuts in Word](https://support.microsoft.com/en-us/accessibility/word/keyboard-shortcuts-in-word).

## M10.1 — everyday formatting and statistics

- Home/Font: selected text strikethrough, native WordprocessingML run shading with a color control and explicit removal, and clear character formatting. Removal clears direct visual character overrides and the named character-style association while retaining direct language/direction metadata, paragraph properties and inline object identities. DOCX/OEX support the native decoration operations; binary DOC leaves unsupported strike/shading controls disabled.
- Home/Font: sentence case, lowercase, uppercase, capitalize each word, toggle case, and Shift+F3 cycling. Changes are a single transaction across a valid contiguous paragraph range and retain rich run properties, source identities where possible, inline objects and selection offsets after length-changing Unicode mappings. Use default Unicode casing with ICU word/sentence segmentation and a sentence-terminal heuristic, not a guarantee of Word's locale-specific casing.
- Home/Paragraph: left/center/right/justify alignment and 1, 1.15, 1.5, 2, 2.5, 3 line-spacing presets. Applies to all selected paragraphs or the caret paragraph. Existing spacing modes are replaced atomically, preserving other paragraph properties. Existing DOC/DOCX adapters serialize both supported properties. Native browser page rendering uses CSS justification; the fallback LTR layout distributes extra width across ordinary interword spaces on wrapped lines, not final lines. Complex-script/final-line/CJK justification and exact Word layout parity remain outside this initial fallback profile.
- Word-count button and document status strip: whole-body/table text word and character counts, characters excluding whitespace, paragraph count, and selected-text statistics. ICU word/grapheme segmentation excludes inline objects and line/paragraph separators from character counts; running stories and background fields are excluded. Immutable paragraph statistics are cached. Counts may differ from Word's language-specific rules.
- Selection-based keyboard shortcuts: Ctrl/Cmd+B/I/U, L/E/R/J, 1/2/5 and Space for clear character formatting; Shift+F3 for case cycling. IME composition and open dialogs are respected. Caret-only pending character-format typing modes are not added. All 22 candidate language catalogs contain the controls; human terminology review remains open.

## Acceptance

Local 31/31 focused writer, layout, and locale tests passed, including native DOC/DOCX roundtrip, source DOCX strike/shading, Unicode length changes, atomic undo, clear formatting, word counts and fallback justification. Typecheck, architecture and desktop build passed. A real sandboxed four-app Electron smoke passed the M10.1 editing workflow plus prior Writer/Slides/Sheets regressions and independent-process checks. The packaged preview verifier exercises the same Word workflow. Exact-source cross-platform CI is required before merge.

## Next implementation batches (proposed)

M10.2: outline levels, heading/navigation and common style management. M10.3: richer page setup, headers/footers and page navigation. M10.4: additional character and paragraph formatting with explicit source-save profiles. M10.5: table and image placement workflow refinements and independent interoperability fixtures. Later stages retain their earlier plan; no full Word parity is asserted.
