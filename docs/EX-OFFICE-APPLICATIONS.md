# EX Office — application identities and distribution

2026-12-03. One repository: xzcode/ex-office. The shared engine, settings, file ownership, backup/recovery, package/protocol IDs and existing installation paths are retained. Previously published tags and assets remain unchanged.

| Application | Formats | Approved V2.4 export key |
|---|---|---|
| EX Office | Suite, PDF, OEX | office-ex (source asset ex-office) |
| EX Writer | DOC, DOCX | word-ex |
| EX Sheets | XLS, XLSX | excel-ex |
| EX Slides | PPT, PPTX | powerpoint-ex |

The owner supplied the new EX Brand V2.4 artwork in master commit 7ca702b91e0fcc5bb7ec476d06dab0f4177c72da. Preserve its exact bytes; no additional background, badge, or redraw. The pinned source manifest contains 49 validated source assets, including the suite source PNG. The build emits 48 checked exports and copies four 128px PNGs into the local UI allowlist. The user-approved product names are independent of the export filenames.

## Runtime and installer design

- Three fixed --ex-editor=writer/sheets/slides selectors start a native modern-format blank document without the suite home. A supplied file takes precedence: its actual format determines the editor. The shared main-owned instance/profile broker enforces authorization, duplicate source detection, recovery and quit protection.
- Home product cards, tabs, and titlebar use the corresponding approved PNG, without a colored backing tile. Windows/Linux document windows use native component icons; Windows sets per-editor AppUserModelID and relaunch icon/command.
- Windows installer creates three Start-menu shortcuts with independent ICOs and uses the component ICO for the six native-format ProgIDs. Existing associations remain optional; no user default is forced.
- Linux DEB installs the three application desktop entries and per-size icons. The system's global MIME icon themes are not overridden.
- macOS suite bundle registers the six file-type icons and includes three thin, separately signed launcher bundles. DMG presents the suite and three sibling launcher apps for copying into Applications. ZIP includes launchers in Contents/Helpers. Each forwards to the single shared suite process; the one persistent Dock icon follows the focused editor, rather than three simultaneous Dock processes. Full process-isolated native application identities would require additional brokered multi-process work.
- Preserve original art, shared engine, existing eight file handlers, profile, recovery data and prior releases.

## Validation and pending platform gates

The earlier PR #11 passed Linux but failed Windows shortcut validation because the shell expanded an 8.3 path to its long path, and failed macOS compilation because an unavailable NSTask convenience selector was used. The integrated candidate verifies actual installed file identity and uses NSTask launchAndReturnError. It adds byte verification for all platform launcher icons and file association icon declarations. These Windows/macOS fixes require native CI; local Linux cannot establish their success.

Local: all 49 source hashes, 18/18 targeted tests, TypeScript/architecture and full desktop build passed. Real sandboxed Linux editor launch smoke 3/3 verifies the actual loaded component PNGs, cold/secondary launches and duplicate-source routing. Existing product window regression 6/6 passed. Dependencies restored from the existing lockfile after historical dependency directories were cleaned. No new dependency, source art or release version change.
