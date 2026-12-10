# EX Office

<img src="assets/ex-brand/icon.png" width="80" height="80" alt="EX Office logo" />

**English** | [简体中文](README.zh-CN.md)

An independent, open-source, cross-platform, offline-first office suite for word processing, spreadsheets, and presentations.

EX Office is written in TypeScript and runs as a desktop application. Its original document models, editing commands, undo/redo history, layout, formulas, and Office format adapters are developed within this project. Electron and general-purpose open-source libraries provide the runtime, compression, XML, and PDF infrastructure. The project does not embed Microsoft Office, LibreOffice, or ONLYOFFICE as its editing engine.

## Download

The latest published development preview is **[v0.1.0-dev.8](https://github.com/xzcode/ex-office/releases/tag/v0.1.0-dev.8)**.

| Platform | Installer |
| --- | --- |
| Windows x64 | [Download EXE](https://github.com/xzcode/ex-office/releases/download/v0.1.0-dev.8/EX-Office-0.1.0-dev.8-win32-x64-setup.exe) |
| macOS Apple Silicon | [Download DMG](https://github.com/xzcode/ex-office/releases/download/v0.1.0-dev.8/EX-Office-0.1.0-dev.8-darwin-arm64.dmg) |
| Linux x64 | [Download DEB](https://github.com/xzcode/ex-office/releases/download/v0.1.0-dev.8/EX-Office-0.1.0-dev.8-linux-x64.deb) |

See [all releases](https://github.com/xzcode/ex-office/releases), [SHA-256 checksums](https://github.com/xzcode/ex-office/releases/download/v0.1.0-dev.8/SHA256SUMS), and the [released source](https://github.com/xzcode/ex-office/tree/v0.1.0-dev.8).

This is a development preview, not a production release. The Windows installer is unsigned; the macOS application uses ad-hoc signing and is not notarized. Keep system security protections enabled and back up important documents.

## Applications

EX Office is the suite and launcher for **EX DOC**, **EX XLS**, and **EX PPT**. The published dev.8 preview uses the new editor names and V2.5 component icons and provides distinct native application executables, processes, application IDs, profiles, file associations and icons. The default installed suite routes native documents to the corresponding editor; explicit tabbed mode remains available. On macOS, copy only the editors you need into Applications; the suite launcher is optional. Keep the suite if you need its PDF viewer or suite-owned OEX/recovery. See [application identity and distribution](docs/EX-OFFICE-APPLICATIONS.md) for platform-specific packaging and verification status. Approved EX Brand V2.5 component icons and the existing suite mark are retained.

## Features

The published dev.8 preview implements a bounded, tested subset of the following features.

| Module | Capabilities |
| --- | --- |
| Writer | DOC / DOCX editing, text styles, tables and merged cells, section layout, headers and footers, automatic page numbers, first/odd/even and multi-paragraph running stories, paragraph pagination; source-backed bookmarks, producer formatting, inert embedded workbook previews; eligible DOCX recovery import and original-preserving cross-run text edits |
| Sheets | XLS / XLSX editing, virtualized cell grid, direct formatting, 48 formula functions, conditional formatting, basic column, line and pie charts, rich text and ordinary named styles; diagonal and independent outline borders in supported XLSX/BIFF8 XLS profiles; eligible XLSX recovery import, source-preserving cell formatting and ordinary cross-sheet formula recalculation |
| Slides | PPT / PPTX editing, text and shapes, images, groups, native merged tables, rich-text selection and paragraph editing, cell formatting, alignment and distribution, presentation mode; eligible PPTX recovery import and source-backed text/table edits |
| PDF | PDF reading and supported document export |
| Desktop | Independent document windows by default (optional tabs), eight file associations, draggable titlebar and resizable panels, undo/redo, native save and save as, previous-version backups, crash recovery, themes, 22 UI locales |

EX Office uses editable-first import for eligible modern DOCX/XLSX/PPTX documents. Where verified, ordinary edits can be saved while preserving original package structures; broader edits can be saved to a separate editable copy. A reconstructed copy may simplify unsupported features and cannot overwrite its authorized source. Unsafe, protected or unrepresentable inputs remain guarded. Embedded Office objects, simplified producer-specific numbering, unresolved styles, old binary formats, advanced layout, formulas, charts, tables, printing, accessibility and reference Office fidelity are not yet fully compatible. The internal .oex draft format is not a Microsoft Office format.

## Development status

- **M0–M7:** development-preview delivery completed.
- **M8:** editable-first import and source-overlay compatibility preview delivered in dev.6. The exact published source passed 352 core tests, 20 independent interoperability scripts, license audit and Windows, macOS and Linux native package/installer verification. Further compatibility work remains open.
- **M9 (merged):** Office-style editing workflows across EX DOC, EX XLS and EX PPT. See [M9 feature development](docs/M9-OFFICE-WORKFLOWS.md) for exact implemented scope and limitations. This work is not in the published dev.8 installers.
- **M10 (merged):** EX DOC everyday editing, heading navigation, page setup, native highlight, table and picture sizing. See [M10 editing](docs/M10-WRITER-EDITING.md). Not in published dev.8.
- **M11–M15 (integrated candidate):** additional XLSX formulas/statistics and chart conversion, editable PPTX layout presets/transitions, shared command search, sparse calculation optimization and source-correlated release gates. See [exact scope and remaining production blockers](docs/M11-M15-INTEGRATED-CANDIDATE.md). Not in published dev.8; formal release readiness is not achieved.
- **Formal release:** not yet certified; advanced Office structures, broader legacy-format coverage, reference Office fidelity, performance, signing, printing, physical IME and human localization review remain open.

See the [M7 exit report](docs/M7-EXIT.md), [M8 editable import](docs/M8-EDITABLE-IMPORT.md), [M8 source overlay](docs/M8-SOURCE-OVERLAY.md) and [exact released source](https://github.com/xzcode/ex-office/tree/v0.1.0-dev.8). The current master documentation may be newer than the published installer source.

## Build from source

Use Node.js 24.x (at least 24.13.0). The initial installation requires npm and Electron downloads; normal document editing runs locally.

```sh
git clone https://github.com/xzcode/ex-office.git
cd ex-office
npm ci --ignore-scripts
npm run setup:desktop
npm run start
```

Linux requires a graphical session, a working Chromium sandbox, and suitable fonts. Do not disable the sandbox.

## Development and verification

Python is used for independent compatibility fixtures and readback tests, not the production editing engine.

```sh
python -m pip install -r tests/requirements.txt
npm run check
npm run test:interop
npm run audit:licenses
npm run build
npm run smoke:desktop
```

See the current [development handoff](https://github.com/xzcode/ex-office/blob/master/docs/HANDOFF.md), [M6 compatibility profiles](https://github.com/xzcode/ex-office/blob/master/docs/M6-COMPATIBILITY.md), and [M7 stability work](https://github.com/xzcode/ex-office/blob/master/docs/M7-STABILITY.md).

## License

Original project code is licensed under the [MIT License](LICENSE). Third-party components retain their own licenses; see [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md). EX Office is an independent project and is not affiliated with Microsoft.
