# EX Office — independent applications and distribution

2026-12-03. One repository, four independently running native application identities. This supersedes the V2.4 thin-launcher implementation (PR #12). Approved V2.4 brand bytes, existing engine, dependencies, persisted native format IDs, and historical releases are unchanged.

| Application | Formats | Bundle / App ID | Export |
|---|---|---|---|
| EX Office | Suite launcher, PDF, OEX | com.officex.preview | office-ex |
| EX Writer | DOC, DOCX | com.officex.preview.writer | word-ex |
| EX Sheets | XLS, XLSX | com.officex.preview.sheets | excel-ex |
| EX Slides | PPT, PPTX | com.officex.preview.slides | powerpoint-ex |

## Independent execution and storage (UI-01, FS-01/02/03, SEC-01)

- Each editor launches a native executable, sets its own application name, stable App ID, icon, profile, Chromium session directory and single-instance lock before creating windows. The suite retains the original Office EX profile. The editors use separate subdirectories at editors/writer, editors/sheets and editors/slides, even when a temporary profile root is specified. Settings, recent documents, recovery, and backup state are not written concurrently by different applications. Existing suite state stays with the suite; no automatic data migration or duplication.
- Each app has its own main process, renderer and document windows, and can quit without quitting the others. Relaunching the same editor reuses only that editor's instance and duplicate-document checks. Dedicated editor homes and menus offer their own document types. Mismatched native file types are rejected by the dedicated editor; users select the corresponding app.
- In the installed suite's default separate-window mode, opening a native document or creating a new editor document launches the corresponding native application. The existing explicit tabbed suite mode remains integrated. A suite-only macOS installation can still open documents itself if its sibling editors were not installed. PDF and existing suite-owned OEX/recovery remain in the suite. Each editor also supports its own OEX drafts.
- Separate profiles mean separate file grants. Existing on-disk source identity verification and atomic replacement remain in force. A private shared per-user write coordination lock serializes physical commits across the four apps; simultaneous saves fail with a retryable conflict instead of racing each other. A dead writer's lock can be recovered with exclusive reaping. An interrupted reaper, PID reuse, or an unsupported local filesystem can conservatively block saves; the lock must not be manually cleared while an application may be saving. No network service or arbitrary renderer-controlled process launch is introduced. External non-EX applications are still subject to the existing non-CAS filesystem limitation.
- The suite keeps all existing file handlers as alternatives without forcing user OS defaults.

## Native distribution

- macOS: four complete sibling .app bundles in the DMG and portable ZIP. Each dedicated editor has its own actual Electron main executable, CFBundleIdentifier, helper bundle identifiers, icons and document declarations. The old native forwarding stub is removed. Each app can be copied independently into Applications, including without the suite. The suite is optional for the three editors; it remains useful for its PDF viewer and suite-owned OEX/recovery. The bundle is ad-hoc signed, not notarized. Complete runtimes increase the package size.
- Windows: one suite installer with four actual executables; EX Writer.exe, EX Sheets.exe and EX Slides.exe carry independent native icons, taskbar AppUserModelIDs and Start-menu shortcuts. The six existing native document ProgIDs point directly to the proper editor. All four executables share installed immutable runtime resources; separate standalone MSI/EXE installers and independent uninstall entries are not part of this change.
- Linux: distinct native executable paths and WM/desktop identities with shared immutable runtime resources and an independent desktop entry and wrapper per editor. Hard links avoid duplicate runtime binary storage. The DEB remains a suite package with shared installation/uninstallation.
- No sandbox relaxation, new dependency, source-brand redraw or old release asset changes.

## Distribution naming and scroll correction

The next preview uses EX-Office-* public artifact names and EX Office.app / EX Office.exe suite executable names. Existing application IDs, format identifiers, profile paths, Windows install root, license file and approved artwork are retained. Previously published dev.7 filenames remain unchanged. Sheets now uses a sticky native viewport rather than offsetting the entire rendered layer asynchronously; the column headers, row headers and corner stay fixed before and after repaint. Native preview and installer verification require scroll geometry evidence.

## Verification and promotion gate

Local Seoul build/typecheck/architecture and targeted identity, IPC, association, write coordination and release tests passed. Real sandboxed development launches concurrently ran the suite, Writer, Sheets, Slides as four distinct main processes with four separate userData/sessionData roots. The same-editor file forwarding and duplicate handling passed; quitting Writer left the other three alive. The final suite routing/native distribution candidate still requires exact-source packaged verification.

The native installer CI now launches all four installed applications together, verifies distinct PIDs/profiles, native executable/association identity, actual format/branding, default suite-to-editor launch, save/reopen of a real XLSX through the dedicated handler, same-app duplicate protection, and independently closing Writer. The release assembly rejects installer evidence missing these gates. Physical desktop Dock/taskbar behavior and platform-specific install acceptance remain subject to native verification; do not publish before the exact candidate passes all three runners.
