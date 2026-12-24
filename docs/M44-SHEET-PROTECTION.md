# M44 — worksheet and workbook edit protection

Base: M43 PR #35 (3b8b0e4c2ed903013573abfd4dc07a622388ca7a). Exact-source verification and Linux packaging passed; check the Windows/macOS jobs before merging. No version or release change.

## Implemented

- Optional native worksheet and workbook structure protection, default-locked cells, explicit unlocked/hidden formula flags, and named editable rectangles without separate range passwords.
- Native legacy XLSX 16-bit password verifier, limited to at most 15 printable ASCII characters. Only the verifier is stored in the document and transaction history; the password is supplied to the explicit revision-bound unprotect command. No password plaintext is written to XLSX or undo history.
- Enforcement in the original DocumentSession mutation authority, checking the complete candidate against stable worksheet IDs, not just button state or patch paths. Locked-cell, batch, whole-map, formatting, worksheet metadata and workbook structure mutations are rejected atomically. Protected worksheets allow value edits in unlocked cells or admitted editable ranges, while preserving cell protection and formatting metadata. Worksheet visibility is not modified by this feature.
- Review/protection ribbon with cell settings, password confirmation, editable range entry, workbook and worksheet protect/unprotect. Hidden formulas are suppressed in the formula bar, grid fallback and formula TSV export; internal rich range copy and formula audit/search UI are conservatively restricted when protected hidden formulas exist. The value remains calculable.
- SpreadsheetML workbookProtection, sheetProtection, protectedRanges and cellXfs protection flags; source-backed edit retains unrelated parts and existing style identity. Unsupported protection metadata and password-protected edit ranges stay protected/read-only. Legacy XLS conversion refuses protected metadata instead of dropping it.
- 22 candidate locale catalogs, no dependency changes.

## Scope and limitations

This is spreadsheet edit protection, not encryption, strong authentication or a security boundary. A legacy verifier is weak and the XLSX XML contains the formula source. Password confirmation does not encrypt contents; editing the file outside EX XLS is not prevented. Only admitted default permission settings, legacy hash, single rectangular named ranges and basic cell locks are supported. Modern salted SHA-based protection, selection restrictions, range passwords/security descriptors, custom allow-format/sort/filter/insert/delete permissions, encrypted workbooks and BIFF8 protection are not implemented. Imported object/scenario permission flags are preserved but the protected-sheet editor conservatively prevents object mutations. Protected sheets reject formatting changes, including input that would automatically change the number format, and workbook-wide name/date-system edits. Undo/redo intentionally restores prior transaction state, including protection changes. Real reference Excel and three-platform exact-source acceptance remain separate gates.

## Evidence

Six focused tests passed: independent known legacy verifier values, wrong-password protection, direct/whole-map/batch mutation authority, workbook structure, hidden formula export, native XLSX source style and protection roundtrip, and unsupported modern profile rejection. Independent openpyxl-authored workbook and worksheet protection, cell flags, native range metadata, editable value changes and re-protection readback passed. The historical external-protected fixture now verifies supported protection import and no-op preservation, while a custom-permission fixture remains protected.

Final full local check 712/712, TypeScript/architecture and desktop build passed. Historical independent XLSX template corpus passed. Real sandboxed Linux four-app smoke passed M34–M44 workflows, actual hidden formula bar, protected edit ranges, password rejection/acceptance, atomic locked-cell paste rejection, workbook lock and actual native XLSX/PPTX save/reopen. Exact-source native matrix still required.
