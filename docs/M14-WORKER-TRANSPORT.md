# M14 calculation worker transport

Continue PR #22 at 384fa08d68045e5e3f0f067c9b4261592643cf1d. Its previous core, Windows and Linux jobs passed; macOS was cancelled (run 48597768588), and the cancelled-job log was unavailable. The PR remains unmerged. This follow-up extends the same branch and triggers a new exact-source CI run.

## Implementation

- Committed model roots record their preceding root via WeakRef and frozen transaction paths in a private WeakMap. Only adjacent, identity-bound committed roots qualify for direct-cell delta generation. Preview models, detached roots, skipped revisions, structural edits and unsupported path shapes use the existing full difference comparison. Undo and redo record the actual applied operations. Weak provenance does not keep old worksheet maps alive.
- Full calculation-worker updates pack numeric cells as pairs of exact row-major coordinates and finite Float64 values in freshly allocated transferable buffers. Nonnumeric scalar records retain original formula/text/boolean/error/blank types. Style, rich-text and workbook resources never cross this boundary. The decoder checks bounds, finite values, duplicate cells, scalar validation and cell budget, then reconstructs the value-only workbook. Nothing in the live session is detached.
- Worker transport keeps the existing full/delta revision protocol, diagnostics, cancellation and stale-response gates. Public non-worker full updates remain unchanged.

## Reproducible transport diagnostic

Run node --import tsx scripts/benchmark-m14-transport.mjs. The generated workbook has 100,000 occupied cells and 1,000 formulas. Seven alternating-order repetitions; old and new delta generation use the same immutable cell identities. The detached shallow root disables only provenance. This is a Node structuredClone comparison, not direct browser IPC, working-set or whole-editor timing.

| Median (ms) | Before | After |
| --- | ---: | ---: |
| Initial encoding + clone/transfer + decoding | 480.10 | 169.53 |
| Adjacent one-cell delta generation | 69.80 | 0.0778 |

The packed numeric data is 1,584,000 bytes (99,000 coordinates/value pairs), plus 1,000 formula records. The worker still reconstructs its sparse value map; this is not a resident-memory certification.

## Acceptance

Local 405/405 full tests, typecheck, architecture check and desktop build passed. New regressions cover all supported scalar types, final worksheet coordinate, actual transfer detachment, invalid buffers and duplicate cells, root identity, immutable provenance, undo/redo and complete comparison fallback. Sandboxed four-application UI smoke passed the existing Writer, Sheets, Slides and independent-process workflows.

Exact candidate native CI remains the merge gate. No version, dependency, signature or published release change. Formal QA-05 and production acceptance remain open.

## Five-run native desktop diagnostic

On the same Seoul Linux host (2 vCPUs, ~3.57 GiB RAM), the final built candidate completed five independent EX XLS cold-process/profile runs with the same 312,907-byte XLSX fixture (SHA256 dbd7766717a86f0528c5dcf426a820523299ec0614bbf02025d8beef5a381781). The comparison is cumulative (earlier PR #21 build versus this PR #22 candidate), not an isolated estimate of the worker optimization alone.

| Metric | Earlier 5-run median | Candidate 5-run median | Goal |
| --- | ---: | ---: | ---: |
| Cold launch (ms) | 1211.36 | 1237.32 | Diagnostic only |
| First open (ms) | 9411.94 | 6879.52 | <=5000 |
| Warm-process reopen (ms) | 8810.19 | 6271.22 | Diagnostic only |
| Edit + 1,000 dependent formulas (ms) | 876.49 | 381.95 | <=200 |
| Single-document sampled process-tree RSS (MiB) | 1036.66 | 1009.68 | <=800 |
| Scroll frame p95 (ms, 300 samples each) | 33.4 | 16.8 | <=33 |

The candidate's sampled single-document RSS maximum is 1090.98 MiB; temporary two-window overlap peak is up to 1474.90 MiB. Shared pages are counted per process. Scroll passes the diagnostic target; load, edit/recalc and memory do not. Compared with the preceding one-run preflight, the new median edit/recalc is not an improvement (349.88 vs 381.95 ms), so do not attribute an isolated native latency gain to this change. The diagnostic was completed before the commit was created; sourceRevision is null and the report includes actual built artifact hashes. No formal QA-05 promotion.

Report: out/m14/xlsx-worker-optimized.json; SHA256 84879ae9c6fe62085a35a007420b801f23fe3e5548dfb28a3483a92aba72a5cb. Full tests, runtime smoke and all five benchmark repetitions completed successfully. The next technical focus is reducing the semantic parser's DOM allocation and the worker's persistent sparse map/index and copy costs, not raising performance limits.
