# M14 XLSX loading and edit follow-up

Base: PR #21 passed all four CI jobs (48529821140) and merged at 6873d7490c00a03bb6bdfaa6c69b3557c2103706.

## Changes

- Pinned OPC inspection hands the semantic XLSX importer at most one already strictly validated large worksheet DOM (largest worksheet >=256 KiB). Exact part digest, pinned options and cancellation checks apply. Private handoff is single-use and releasable. Other parts are still validated, and unscoped opens still parse normally. No worksheet/format acceptance gates are removed.
- XML namespace scopes are shared only when no declaration changes them; duplicate names, unbound prefixes, prohibited constructs, XML budgets and cancellation are unchanged.
- Initial DocumentSession validation is unchanged. Copy and deep-freeze validated input in one traversal, without adopting caller-owned objects.
- Finite numeric substitutions in existing unstyled number-only cells of the internally validated immutable session preserve exact structural/node/text budget shape, style references, table headers, and filter-key type invariants. The special case is restricted to direct set operations of identical numeric-cell shape. Other operations and public previews retain full validation. Undo, redo, atomicity and immutable snapshots remain intact.
- Value-only worker transport skips identical cell objects and unnecessary removal scans; same-count deletion/insertion is still detected.

## Measurements

Seoul Linux, Node 24.21.0, 2 vCPUs, 3.57 GiB RAM. Same generated native XLSX (312,907 bytes, SHA256 dbd7766717a86f0528c5dcf426a820523299ec0614bbf02025d8beef5a381781), 100,000 occupied cells and 1,000 dependent formulas. Three sequential Node stage measurements each, before and final candidate, excluding the discarded run that overlapped full regression.

| Node diagnostic, median ms | Before | After |
| --- | ---: | ---: |
| Format inspection and native editable import | 6748 | 4464 |
| Session construction | 772.72 | 454.09 |
| Plain number edit/model transaction | 515.11 | 103.51 |
| Delta creation | 129.84 | 77.04 |

The standalone formula calculator timings did not improve consistently; the gains are parsing, session creation, model edit and delta generation. A proposed general Reflect.ownKeys validation change was reverted after benchmarking a regression.

Actual sandboxed Electron diagnostic: previous five-run medians compared with one final-candidate preflight only, not a certified A/B result.

| Metric | Earlier median | Candidate preflight |
| --- | ---: | ---: |
| First XLSX open (ms) | 9411.94 | 6948.74 |
| Warm process reopen (ms) | 8810.19 | 6578.98 |
| Edit + 1,000 dependent formulas (ms) | 876.49 | 349.88 |
| Sampled single-document RSS (MiB) | 1036.66 | 980.74 |
| Scroll frame p95 (ms) | 33.4 (300 frames) | 33.3 (60 frames) |
| Cold launch (ms) | 1211.36 | 2085.3 |

This preflight is a single run with a larger cold-launch time, not a demonstrated whole-app speedup or peak-memory certification. The source field is null because the benchmark predates committing the candidate; generated artifact hashes are in the report. Local report SHA256 05408b1105515bef3b6f0732077b532b7d7e24ce7e8a0b78781b4532d9c00d8d at out/m14/xlsx-optimized-preflight.json. No QA-05 or formal-release gate is promoted. Full 5-run native comparison, the 5s/200ms/800MiB goals, actual installer metrics and the formal production gates remain open.

## Acceptance

Final local typecheck, architecture, 402/402 full core tests and build passed. New cases cover exact-byte/private DOM handoff, scoped/unscoped equivalence, immutable session copying, invalid numeric batch rejection, undo/redo, and same-count delta changes. Real Electron XLSX diagnostic opens, calculates, reopens and edits the generated 100k-cell workbook successfully. Exact-source CI is required before merge. No release, version, dependency or branding change.
