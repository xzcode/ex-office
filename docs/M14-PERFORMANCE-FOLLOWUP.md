# M14 performance and distribution follow-up

Baseline: integrated PR #20 merged at 13057a4e0a55ec2a4a7db87db2008bb58900768d. Exact PR CI 48443591051 passed core verification and all three native platform jobs. The published preview is still v0.1.0-dev.8.

## Implemented optimizations

1. Compact application JavaScript through esbuild syntax and whitespace minification, retaining symbol names, source maps in the build and all legal notices in distribution. Fonts, runtime sandbox, application identities and native installers are unchanged.
2. Build PDF.js once as the fixed local ESM asset pdf-engine.js. The editor and isolated print renderer both use a literal dynamic import; build metadata rejects embedded duplicate copies. The asset is explicitly enumerated by the local protocol and package verifier. No external or request-controlled executable paths are introduced.
3. Initialize the dedicated print partition and its second resource map only on the first real print/export request. Maintain the original deny-by-default request policy, CSP, sandbox and sender binding. Failed initialization remains failed; owner liveness is checked again after asynchronous initialization.

### Size measurements

Node v24.21.0, same Seoul host, same source baseline and esbuild configuration except compaction/deferred PDF engine. Includes the application-generated top-level .js and .cjs bundles (not Electron, fonts, upstream PDF worker, maps, archives or installer metadata).

| Metric | Base | Compact only | Compact + shared PDF engine |
| --- | ---: | ---: | ---: |
| Bytes, generated JavaScript | 6,998,543 | 5,486,072 | 4,830,842 |
| Sum of separately gzipped bundles (level 9) | 1,460,013 | 1,328,560 | 1,165,984 |
| Initial editor renderer bundle bytes | 3,162,253 | 2,507,781 | 1,858,343 |

Total generated JS decreases 30.97%, gzip diagnostic decreases 20.14%; renderer bundle decreases about 41.2%. These are not installer compression ratios. Four independently runnable macOS bundles still contain their own runtime.

## Native diagnostic benchmark

Run npm build, then node --import tsx scripts/benchmark-m14-desktop.mjs on a sandbox-capable desktop host. Defaults to five measured repetitions per editor; OFFICE_EX_BENCH_EDITOR selects an individual editor and OFFICE_EX_BENCH_PREFLIGHT=1 is a single-run diagnostic only. OFFICE_EX_BENCH_OUTPUT selects the report path. The benchmark creates synthetic DOCX (20 pages), XLSX (100,000 occupied cells and 1,000 dependent formulas), and PPTX (30 slides and 300 shapes); tracks the new native document window; opens identical copies for warm-process measurements; records data after each iteration. On Linux it samples the sum of process-tree RSS (shared pages counted separately), distinguishes transient overlapping-window peak RSS from single-document samples, and measures actual Sheets animation-frame intervals and edit/recalculation latency. Cold launch means fresh process/profile, not evicted OS filesystem caches. The earlier diagnostic preflight was interrupted because the J1 cell was outside the viewport. The new fixture uses B1 for the formula check.

Do not mark QA-05 verified from this diagnostic: it covers modern formats on one host, does not yet cover DOC/XLS/PPT, Word input or PPT drag p95, physical desktop performance, or all required memory and startup measurements. Existing formal budget thresholds are unchanged.

## Acceptance

Local typecheck, architecture check, build and real sandboxed Linux four-application regression passed. Isolated native PDF export, open/search, close and rejection of external/file requests passed on the optimized build. Package verification now exercises the same PDF workflow, in addition to existing native format and installer checks. Exact-source three-platform CI is required before merge. No published release or version change; formal publisher signatures, notarization and reference Office acceptance remain open.
