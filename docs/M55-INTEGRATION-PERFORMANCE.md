# M55 — editor integration, lifecycle and performance review

## Scope

Continue from the M54 shared-workbench candidate, then complete the three
editor batches documented in M54-EDITOR-POLISH.md. This milestone addresses
concrete interaction defects and view lifetime costs; it does not redefine
the formal QA-05 budgets or certify full reference Office compatibility.
Requirements: UI-01, WRT-03, SHT-02, SLD-02, ARC-02, QA-02/05 and I18N-02/04.

## Cross-editor corrections

- Keep each product name visible in a compact titlebar. The M54 Windows
  installed-app check failed because the <=1100px rule hid the brand name.
  The layout is corrected; the original branding assertion stays intact.
  The 880px shared helper now also checks visible branding and the Home,
  Save and About control bounds, including Arabic RTL/dark mode.
- Opening the already active file uses the same no-op navigation path as
  reselecting its document tab. Its editor and calculation are retained.
- Completing inspection of a background file updates tab metadata without
  replacing the active workspace. A pending formula draft in another
  document survives. Tab aria-busy reports real loading/saving state.
- Saving an editable copy in a background tab likewise does not remount
  the active editor. Existing source-preservation and save guards remain.
- A populated ribbon command search closes on Escape and restores the
  command-search button's focus. Search-input browser clearing no longer
  consumes the first cancellation.
- View-owned cleanup runs before DOM replacement, using weak ownership
  and idempotent registrations. Writer timers, resize observers and image
  callbacks; Sheets observers, animation frames, stale view callbacks,
  audit workers and argument previews; Slides observers/frames; and PDF
  detachment follow the mounted workspace lifetime.
- Writer navigation reuses stable outline/page nodes and unchanged page
  previews. Re-selecting a worksheet or slide retains the mounted editor.
  Slides retain lazy previews and coalesce slider-driven zoom repaint.

Cleanup does not commit or discard document edits. Models, transactions,
format validation and native save paths retain their existing safeguards.
No dependency, schema, format-limit, function-registry or version change.

## Native regression design

`scripts/m55-workspace-check.mjs` observes actual ResizeObserver,
IntersectionObserver and Worker instances in an isolated test profile.
It delays delivery of one real format-worker result; it does not replace
the parsed document or invent a worker response. After the user switches
back and types a draft, the background tab's completed aria-busy state
synchronizes the assertion.

The helper verifies the retained grid node and formula draft, cancellation
without a source change, native XLSX source/cache readback, duplicate-file
no-op navigation, an actual calculation worker before leaving the sheet,
its termination during the switch, 18 further document switches without
detached observer targets, and return to the shell's baseline observer
count and zero workers after closing all documents.

The per-editor helpers exercise real DOCX/XLSX/PPTX UI and native save:
named styles and atomic undo, 16-sheet overflow and multiline formulas,
eight-slide page commands/reordering and source preservation. Original
M31/M32 formula assistance and argument-wizard assertions remain intact.
All four new helpers are included in packaged native acceptance.

## Measurement method and interpretation

The native benchmark uses five fresh-process/profile launches and five
cold/warm file-open pairs per editor, generated 20-page DOCX, 100,000-cell
XLSX with 1,000 A1 dependents, and a 30-slide/300-shape PPTX. It records
actual sandboxed Electron readiness, formula results, scroll frame timing,
and Linux process-tree RSS. Cold means a fresh process/profile, not an
evicted OS filesystem cache. A file open includes creation of a document
window. Peak RSS includes brief old/new-window overlap; single-document
RSS is sampled and is not a peak or unique/private memory.

The test host has an Intel Xeon E5-26xx v4 CPU and approximately 3.57 GiB
RAM, rather than the initial 16 GiB reference machine. Headless timing is
diagnostic. The original QA-05 goals remain unchanged. Input-to-paint,
physical display/IME, all six format variants and total-process peak
certification are not inferred from these modern-format measurements.

Baseline source: local e296533bb3d867b055c459fe6a6602d9747eafab,
remote 9ad6f456be0fb9c3ddfc7906e1cde286251a3daf, identical tree
9a5a599392f28710e10a66babe2584aaf288de77.
Raw data and executable hashes are in docs/benchmarks/m55-baseline-desktop.json.
Final measurements are added with their measured source revision.

An independent five-sample Node pipeline profile is retained as
docs/benchmarks/m55-sheets-pipeline.json; its fixture uses the same occupied
cell/formula counts, with formulas in J1:J1000. It is a stage diagnostic,
not a substitute for native IPC or first-paint measurements. Median stage
costs were approximately 4.33 s format/XML inspection, 309 ms structured
clone, 462 ms session validation/copy, 102 ms worker packing, 66 ms unpacking
and 470 ms initial calculation. Median combined stages were 5.77 s.

These results identify the format/XML path as the dominant large-file
cost on this host. Do not remove source validation, overwrite protection,
immutable model ownership or workload limits to improve a benchmark.
A separate format-reader optimization needs explicit equivalence and
malformed-input evidence. Large-workbook opening, recalculation and memory
budgets remain open if the measured results exceed the original targets.

## Verification checkpoint

Targeted native acceptance passed for Doc, Xls, PPT, shared narrow-window
navigation, background completion and lifecycle cleanup. Final full local
regression, measured candidate comparison and exact-source Windows,
macOS ARM64 and Linux package/installation results are recorded in HANDOFF.
No public release is claimed here. Full reference Office, human locale
review and physical IME/accessibility acceptance remain separate.
