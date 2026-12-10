# M11–M15 integrated development candidate

Base: M10 PR #19 merged at 7b07daf945135fd544f9aa81d5739de3083e3cad after CI run 48289035785. Published release remains v0.1.0-dev.8.

## Implemented in this candidate

- M11: 14 additional statistical and text functions (MEDIAN, LARGE, SMALL, STDEV, STDEVP, VAR, VARP, SUMPRODUCT, EXACT, SUBSTITUTE, REPLACE, FIND, SEARCH, REPT), bounded evaluation, XLSX round trips, selection statistics that exclude filtered/hidden cells and stale formula caches, and undoable chart kind conversion with existing series and anchors. SUMPRODUCT is limited to equally shaped references/ranges; new functions are not claimed for the legacy BIFF8 save profile.
- M12: editable title, title/content and two-column slide layouts; native PPTX fade and directional wipe with speed and apply-to-all; actual slideshow playback and reduced-motion handling. Original source transitions can be changed without replacing unrelated source parts. Unsupported legacy PPT transitions, automatic timing, sound and complex effects remain protected. The layout presets are not an arbitrary master editor or an object-animation timeline.
- M13: shared localized ribbon command search, Alt+Q and keyboard navigation, activating existing permitted controls. All 22 candidate locale catalogs include the new commands. This is a targeted usability improvement rather than a completed full visual redesign or human language review.
- M14: selective narrow-range sparse column-index merging, preserving row order and calculation budget checks; previous sheet lookup uses a map. Dense scans still enforce the existing budget. No claim of completed memory, startup or installer-size optimization.
- M15: formal-release checks require an explicit source revision and evidence matching that revision; old passing evidence cannot certify a different candidate. External candidate evidence can be supplied with OFFICE_EX_RELEASE_EVIDENCE and OFFICE_EX_SOURCE_SHA (or the CI GITHUB_SHA). Preview versions cannot pass formal-release checks. Automated native verification exercises selection statistics, ribbon search and editable slide layouts/transitions.

## Measured local performance

Seoul Node 24 environment, 20,000 unrelated populated rows, sparse SUM(A1:B20000) fixture; seven repetitions, median. Baseline is the same implementation with the selective narrow-range branch removed.

| Measurement | Baseline | Selective traversal |
|---|---:|---:|
| Initial calculation steps | 40,036 | 20,039 |
| Incremental calculation steps | 20,029 | 32 |
| Initial median runtime | 80.88 ms | 72.59 ms |
| Incremental median runtime | 14.49 ms | 9.71 ms |

These are workload-specific measurements, not whole-application speed or memory certification.

## Acceptance and publication boundary

The M10 baseline passed exact native Windows, macOS and Linux CI. New workflows have model regression tests and local sandboxed desktop smoke evidence. The final candidate requires its own complete automated and native CI. Formal production readiness remains false: the reference Microsoft Office six-format corpus, broader legacy DOC/XLS/PPT acceptance, production installers, publisher signature/notarization, whole-app performance and RSS, human locale review, and native IME/print acceptance are open or blocked. See docs/verification/m5/release-gates.json. Do not promote a development preview to a formal release by changing its label. No published release, version, brand or dependency change is included in this candidate.

## 2026-12-10 — M12 native acceptance correction

PR #20 run [48319371188](https://github.com/xzcode/ex-office/actions/runs/48319371188) passed core verification, interop and license checks. All three native archive checks failed at the same PPTX assertion: the test assumed an inserted layout was the last slide. The actual editor inserts after the current slide. A sandboxed Seoul Linux Electron reproduction on the candidate saved three native slides in order: original `Beta keep Beta`, the new two-column slide (three editable text shapes and a rectangle), original `Beta`. Every slide had the expected rightward slow wipe. The old last-slide assertion returned false; native save, parsing, and reopening succeeded.

The corrected shared UI check explicitly inserts after the first of two fixture slides and checks that the inserted slide is selected and the original slide IDs retain relative order. The archive check uses that exact index and count, requires the exact four object types and three editable texts, asserts the original slide texts/order, and checks all transitions. Focused sandboxed desktop save/parse/reopen with the corrected assertions and both M12 model/native roundtrip tests passed. No editor implementation, source data, security checks, version or release gates changed. Full exact-source three-platform CI is still required before merge.

## Accepted integration and M14 follow-up

Corrected PR #20 passed core and three native platform jobs in [CI 48443591051](https://github.com/xzcode/ex-office/actions/runs/48443591051), merged at 13057a4e0a55ec2a4a7db87db2008bb58900768d. Subsequent targeted build compaction, deferred PDF engine and desktop diagnostic are documented in [M14 performance follow-up](M14-PERFORMANCE-FOLLOWUP.md). The full QA-05 and formal production gates remain open.
