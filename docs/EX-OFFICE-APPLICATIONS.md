# EX Office — application identity and distribution plan

2026-12-02. Repository rename verified: xzcode/ex-office (GitHub repository ID 1469921872). Public suite name follows EX-first naming V1.0. Existing release tags and actual artifact filenames, pinned EX Brand artwork, package/protocol IDs, registry registration keys, bundle identifier, AppID, installation paths, profile and recovery data remain compatible.

## Recommended architecture (proposal; no repository split)

Keep the current monorepo and shared packages. Writer, Sheets and Slides already have separate domain and UI modules. Offer three independent application entry points with their own product identity; continue to ship a unified suite and optionally support per-component installation later. Shared file access, formats, undo/redo, theme/i18n, PDF and safety layers remain single-source. Avoid three copies of Electron and three independent release trains unless isolation/distribution requires it.

| Application | Native formats | Proposed icon glyph | Existing EX Brand palette family |
|---|---|---|---|
| EX Writer | DOC, DOCX | Page outline with three text lines | navy-blue |
| EX Sheets | XLS, XLSX | Cell grid with strong vertical/horizontal dividers | green |
| EX Slides | PPT, PPTX | Presentation board with a diagram | copper |
| EX Office | Suite launcher, PDF, internal draft | Existing approved office-ex logo | copper (unchanged) |

Names and glyphs are proposed child identities, not newly approved artwork. They are not Microsoft logos or Microsoft product names. Under [EX Brand's locked direction](https://github.com/xzcode/ex-brand/blob/master/BRAND_LOCK.md), new official icons must be produced centrally from the fixed new-product template and exact shared badge, reviewed at small sizes, approved by the owner, and consumed from pinned exports. The template needs the exact reference master and verified shared extraction; do not invent replacement artwork or edit the existing suite icon.

## First implementation

- Canonical repository and EX Office display copy, including README, app chrome, About, locale catalogs, installer display labels and active release metadata.
- The current runtime retains the existing userData path and app/package/protocol/association identities. Old artifact basenames remain valid for published and compatible preview distribution.
- Editor windows and tabs select EX Writer / EX Sheets / EX Slides identity by the semantic editor kind, with filename-extension fallback during load. Existing colored functional glyphs distinguish types; the suite mark is unchanged. Native OS-level taskbar/dock/launchpad/file icons are still the suite icon.
- Keep compatibility and source-editing behavior unchanged.


## Independent editor launchers — implementation

The owner accepted the single-repository design and will design the official child icons.

- Three fixed launcher selectors --ex-editor=writer/sheets/slides open corresponding modern native documents without displaying the suite home. When a supported file is supplied, the actual format selects the editor. All launches share a main-owned process/profile, file authorization, duplicate detection, settings, recovery and quit protection.
- Windows installer creates three Start-menu shortcuts and uses matching per-editor AppUserModelID metadata on document windows. Linux DEB adds three desktop entries with format-specific MIME declarations. On macOS, the DMG contains the suite and three thin sibling launcher apps for copying together into Applications; the ZIP contains the launchers inside Contents/Helpers. They start the existing suite binary and exit, not three persistent Dock processes.
- Existing eight file associations and user defaults, prior profile, install paths, app IDs, pinned suite artwork and old release assets remain unchanged.
- Reserved EX Brand asset keys: ex-writer, ex-sheets, ex-slides. Await centrally approved transparent PNG exports (16,24,32,48,64,128,256,512,1024), ICO, ICNS and checksummed provenance. OS launchers use the suite logo for now; in-window functional marks distinguish document types. No child logo was generated or declared approved.
- Local actual sandboxed Linux Electron smoke passed 3/3 launch flows and 6/6 existing product-window flows. Native Windows/macOS launch and install behavior, Linux DEB registration/removal and taskbar grouping require the candidate's platform CI; the local CentOS host lacks dpkg-deb.
- No additional repository or engine fork, no new dependencies, and no new release publication. Persistent separate macOS Dock application identities require a further brokered multi-process design if requested.
