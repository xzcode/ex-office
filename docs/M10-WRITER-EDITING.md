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

Local 31/31 focused writer, layout, and locale tests passed, including native DOC/DOCX roundtrip, source DOCX strike/shading, Unicode length changes, atomic undo, clear formatting, word counts and fallback justification. Typecheck, architecture and desktop build passed. A real sandboxed four-app Electron smoke passed the M10.1 editing workflow plus prior Writer/Slides/Sheets regressions and independent-process checks. The packaged preview verifier exercises the same Word workflow. Exact-source cross-platform CI passed (48084740781), and PR #18 merged at 665da3410790d847a75915afe25a3212e57bed94.

## Next implementation batches (proposed)

M10.2: outline levels, heading/navigation and common style management. M10.3: richer page setup, headers/footers and page navigation. M10.4: additional character and paragraph formatting with explicit source-save profiles. M10.5: table and image placement workflow refinements and independent interoperability fixtures. Later stages retain their earlier plan; no full Word parity is asserted.


## M10 completion candidate (M10.2–M10.5)

The remaining implementation is consolidated in one candidate, with no change to published dev.8.

### M10.2 — outline navigation and styles
- Actual effective Word outline levels from existing paragraph styles and direct properties drive the page-mode headings sidebar. Selecting a heading locates its paragraph/page; current selection is indicated. Body text (outline level 9) is excluded, as are table-cell paragraphs and running stories.
- Set levels 1–9 or Body Text on selected body paragraphs atomically. Outline level controls document structure, not automatic replacement of font styling. Apply existing named paragraph styles across a valid contiguous selection, optionally resetting direct paragraph overrides. Native style definitions and default styles remain immutable; creating/editing arbitrary DOCX named style definitions is not claimed.

### M10.3 — page and section workflow
- Normal/narrow/wide margin presets and current/all-section page setup. Validate every target first and apply one undoable command; reject page sizes that would overflow existing objects or running-story distances.
- Physical-page jump, previous/next and thumbnail navigation follow the selected page and caret in page mode.
- Header/footer dialog supports link to previous, explicit blank story (to suppress inherited text), and page numbering independently from story text. Native story parts and relationship metadata are preserved where unchanged; unsupported native story layouts remain protected.

### M10.4 — advanced character and paragraph controls
- Font grow/shrink changes each selected run based on effective size, rather than flattening a mixed-size selection.
- Native WordprocessingML text highlight palette (including explicit no-highlight), separate from arbitrary run shading. Model validation, clipboard, native DOCX read/write, page rendering and canvas preview support the property. Legacy DOC keeps unsupported highlight disabled; no unsupported conversion silently drops the property.
- Custom line spacing: multiple, exact, at least. Mutually exclusive spacing modes replace one another across selected paragraphs. Positive whole twips for exact/minimum modes. Existing layout warnings and fidelity limits still apply.

### M10.5 — table and picture workflow
- Total table width, equal column distribution, explicit uniform cell padding. Preserve row/cell IDs, merges and contents; reject geometry that would clip images or exceed available width. Existing supported source table markup is retained.
- Natural-ratio picture height, fit and reset-to-original-size (bounded by usable page/cell geometry), preserving original resource bytes. Embedded workbook preview geometry remains immutable. Floating wrapping/anchoring and arbitrary cropped drawings are still outside this profile.

### Verification and limits
The M10.2–M10.5 targeted model/locale cases and M10.1 regression cases passed (19/19). The real sandboxed Electron four-app smoke passed title navigation, page settings and jump, native highlight, custom spacing, table sizing/padding and existing DOC/XLS/PPT workflows. A new independent python-docx producer/readback case verified native named heading, text highlight, exact source-format table/image edits, minimum line spacing, and byte-identical non-document parts. This test is wired into the existing interoperability command; the new UI test is wired into packaged preview verification. Exact-source Windows/macOS/Linux CI remains the merge gate.

M10 is a bounded daily-editing milestone, not full Word parity. More advanced character features (including arbitrary typography and baseline shifts), new native named style definitions, table layout variants, floating objects, complex page layouts, and full print/PDF visual fidelity remain future work. No dependency, product name, version or published release change.

## Accepted baseline

PR #19 passed the exact core and native Windows/macOS/Linux matrix (48289035785) and merged at 7b07daf945135fd544f9aa81d5739de3083e3cad. Published dev.8 remains unchanged.
