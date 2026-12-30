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
## Five-run candidate comparison

Candidate source: local `36465979b29fd92e1b592b017c6ecc989101cd4f`,
GitHub `9caff41a158b04eeb21630e5c0d68fd088bf6266`; both have exact tree
`e8a2800cede64ba70c2f22e54b13ac090997bd55`. Raw candidate data and executable
hashes: `docs/benchmarks/m55-final-desktop.json`. The run completed with exit 0
on 2026-12-30 at 17:29 Asia/Kuala_Lumpur. These numbers describe the first
integration candidate, before the platform-specific thumbnail-layout correction
below. The raw report remains tied to that exact source rather than being
relabeled as a measurement of a later build.

Both columns report median / maximum. Time values are seconds and memory
values are MiB (2^20 bytes). RSS includes the Electron process tree.

| Editor | Measurement | Baseline median / max | M55 median / max |
|---|---|---:|---:|
| Doc | Cold launch (s) | 1.33 / 1.53 | 1.33 / 1.62 |
| Doc | First open (s) | 2.85 / 3.63 | 3.24 / 3.92 |
| Doc | Warm reopen (s) | 2.65 / 2.73 | 2.75 / 2.78 |
| Doc | Sampled single-document RSS (MiB) | 769.24 / 789.32 | 778.99 / 799.55 |
| Doc | Peak RSS with temporary window overlap (MiB) | 989.65 / 1017.02 | 1022.43 / 1031.14 |
| Xls | Cold launch (s) | 1.38 / 2.00 | 1.38 / 1.55 |
| Xls | First open (s) | 7.52 / 8.11 | 7.06 / 7.30 |
| Xls | Warm reopen (s) | 6.81 / 6.86 | 6.55 / 7.17 |
| Xls | Sampled single-document RSS (MiB) | 959.42 / 1016.13 | 963.24 / 1012.68 |
| Xls | Peak RSS with temporary window overlap (MiB) | 1369.90 / 1386.87 | 1375.44 / 1383.61 |
| PPT | Cold launch (s) | 1.24 / 1.68 | 1.28 / 1.35 |
| PPT | First open (s) | 2.60 / 2.96 | 2.73 / 3.22 |
| PPT | Warm reopen (s) | 2.26 / 2.36 | 2.21 / 2.50 |
| PPT | Sampled single-document RSS (MiB) | 732.36 / 755.75 | 749.35 / 761.84 |
| PPT | Peak RSS with temporary window overlap (MiB) | 943.46 / 958.56 | 960.43 / 966.25 |

| Xls interaction (ms) | Baseline median / p95 / max | M55 median / p95 / max |
|---|---:|---:|
| 1,000-dependent edit to visible result | 387.91 / 442.16 / 442.16 | 427.05 / 528.89 / 528.89 |
| 100k-cell scroll frame | 16.70 / 33.40 / 83.30 | 16.70 / 16.70 / 50.00 |

The observations are mixed. Xls first-open and warm-reopen medians decreased
from 7.52/6.81 s to 7.06/6.55 s, and sampled scroll-frame p95 decreased from
33.4 ms to 16.7 ms. Doc first-open median increased from 2.85 s to 3.24 s,
and the Xls dependent-update median increased from 388 ms to 427 ms.
Sampled memory did not materially decrease. Five non-interleaved runs on a
shared virtual host do not establish causality or a general speedup. No
performance improvement is inferred merely from removing unnecessary remounts.

Against the unchanged QA-05 numeric goals, the observed Doc open time is
above 2 s; Xls open time remains above 5 s, its 1,000-dependent edit/result
latency remains above 200 ms, and its sampled single-document RSS exceeds
800 MiB. PPT first-open median is below 3 s but its 3.22 s maximum exceeds
3 s. All three cold-launch maxima are below 3 s. Xls scroll-frame p95 is
below 33 ms in this run, with a 50 ms worst frame. These are diagnostic
comparisons: the open metric includes new-window creation and the recalc
metric includes UI delivery. The original contracts are not silently changed.

Doc/PPT sampled single-document RSS below 800 MiB does not certify their
peak single-document memory. The reported process peaks include old/new
window overlap. Input-to-paint, slide dragging, physical display/IME, old
format variants and reference-machine acceptance were not measured here.
QA-05 therefore remains planned/open, including large-file opening,
recalculation and memory. The measured regressions remain visible evidence
for follow-up profiling, rather than being relabeled as successful optimization.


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
budgets remain open: the candidate measurements exceed their numeric targets.

## Platform feedback: thumbnail scrollbar feedback

The first exact-source run, GitHub Actions 52721713570, passed verify and
the Linux extracted/installed gates. Windows extracted and installed
acceptance also passed. macOS extracted acceptance failed at the original
M18 first thumbnail click after a slideshow: the target was visible but
its geometry remained unstable for the entire 30-second click timeout.

The issue was reproduced in a sandboxed native Linux window by changing
its actual content size from 880 x 575 to 880 x 666. At a rail height of
361 CSS px, a vertical scrollbar repeatedly appeared and disappeared;
rail client width alternated 157/142 px, thumbnail height alternated
108.125/116.5625 px and the second thumbnail's y position alternated
350.125/358.5625 px. Reserving a stable scrollbar gutter broke this sizing
feedback and allowed the original unforced click after presentation exit.

The correction adds a stable scrollbar gutter to the thumbnail rail. The
new regression first failed against the old build with two alternating
geometry states where one stable state was required. After the CSS change,
the unmodified M18 helper and the full M54 PPT helper passed with exit 0
and no renderer page errors, including actual native PPTX save/readback
and reopen. The helper resizes the real native window, asserts the last
12 sampled frames have identical geometry, then checks ordinary clicks
before and after presentation exit. No forced clicks, relaxed timeouts
or removed assertions are used. The first failed platform result is
retained here; corrected-source platform acceptance is required before merge. The follow-up PPT measurement is recorded
separately so the earlier three-editor data keeps its original provenance.

## Five-run PPT confirmation after the layout correction

Only PPT changed in the platform correction. Its five cold/warm runs were
repeated independently with the same 30-slide/300-shape fixture hash and
measurement script. Doc/Xls measurements above keep their earlier source
revision; their unrelated workloads were not rerun for this PPT-only CSS fix.

Measured local source: `d5aa7fc592fddc4514ad01bdfa224119cfab824f`.
Equivalent GitHub source: `d937448c1741eb417b92e095659329edaaaad554`.
Exact shared tree: `2aea241a0d64afeb3cd6378b80f28ef38a818d8c`.
Raw data: `docs/benchmarks/m55-slides-layout-fixed.json`.
Completed with exit 0 at 2026-12-30 17:47:15 +08 (Asia/Kuala_Lumpur).

| PPT measurement | Baseline median / max | First M55 median / max | Corrected M55 median / max |
|---|---:|---:|---:|
| Cold launch (s) | 1.24 / 1.68 | 1.28 / 1.35 | 1.32 / 1.86 |
| First open (s) | 2.60 / 2.96 | 2.73 / 3.22 | 2.73 / 2.89 |
| Warm reopen (s) | 2.26 / 2.36 | 2.21 / 2.50 | 2.44 / 2.69 |
| Sampled single-document RSS (MiB) | 732.36 / 755.75 | 749.35 / 761.84 | 745.42 / 752.90 |
| Peak RSS with temporary window overlap (MiB) | 943.46 / 958.56 | 960.43 / 966.25 | 964.01 / 1014.92 |

This confirmation checks the corrected build; it does not isolate the CSS
change from host timing variation. The separate native regression provides
direct evidence for the removed scrollbar feedback. Formal QA-05 remains
open, including single-document peak memory and physical dragging/painting.

The benchmark records JavaScript build hashes. For the CSS-only correction,
additional assets were hashed immediately after the run on the same source:
`packages/ui/styles.css` SHA-256 `a12d8d8ae0ca255176ff1aea5793defb678dc8f26c5c132d500622aa77b29fd9`;
generated `dist/ui/styles.css` SHA-256 `8b710d7d966c1b63f3c4eb40cb5834da7c2a9483f0fcabcf401f14a90a7ed0d8`.
The generated stylesheet includes additional engine styles and is therefore
expected to differ from the source stylesheet.

## Native dialog acceptance synchronization

Corrected-source CI 52724619959 passed the full 996-test verify job and
independent interop. Linux passed the original M18 thumbnail/presentation
checks, then failed the M54 command-search focus assertion. This was a
separate acceptance synchronization defect rather than a scrollbar failure.

A native event trace without changing product behavior showed that after
the Escape handler returned, the dialog was already closed (`open=false`)
but still connected and focus was on `sheets-scroll`. The same keydown
microtask observed the same intermediate state. Only the later native
`close` event callback removed the dialog and restored focus to
`ribbon-command-search`. Waiting for a hidden input did not establish that
this callback had run.

The command-search and Writer style-cancel helpers now wait within a
bounded deadline for real DOM removal and the required focus state, then
retain their original focus, revision and selection assertions. Both
targeted sandboxed native helpers passed with exit 0; syntax and diff
checks passed. These synchronization changes do not change product focus behavior, force
focus, remove assertions or substitute a fixed sleep. The earlier product measurements
remain tied to their exact revisions; a test synchronization correction
does not warrant repeating unrelated performance workloads.

## Verification checkpoint

Targeted native acceptance passed for Doc, Xls, PPT, shared narrow-window
navigation, background completion and lifecycle cleanup. Final full local
check passed 996/996 with no failures or skips; TypeScript, architecture and
build passed. Unmodified M31/M32 native formula/save regression passed. The
five-run first-candidate comparison is complete above. The initial platform
results and discovered macOS layout defect are recorded above. Corrected-source
Windows, macOS ARM64 and Linux package/installation CI must pass on PR #51
before acceptance.
No public release is claimed here. Full reference Office, human locale
review and physical IME/accessibility acceptance remain separate.
