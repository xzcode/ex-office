# M41 — advanced conditional formatting

Base: PR #33 M38–M40 accepted exact-source CI 51490822454 (verify and Windows/macOS/Linux packaging) and merged as ed6367d6a1aaa3a9a3741bf55fab0a804f8792eb. No public release/version change.

## Implemented

- Existing numeric cellIs plus seven advanced rule types: two/three-stop colorScale, dataBar, iconSet, duplicateValues, uniqueValues, top10 (top/bottom, count/percent), expression.
- Thresholds: minimum/maximum, number, percent, inclusive percentile; icon strict/inclusive comparisons, reverse order and show-value options. Sixteen standard 3/4/5-icon set identifiers admitted. Native min/max length for standard data bars; bounded linear grid visualization. Icons use local approximate glyphs, not Microsoft artwork.
- Real derived worker projection over sparse represented cells and current computed/spill values; formula rules evaluate the actual original calculator at the shifted relative target, including empty target cells. No formula or source cell-style mutation. Priority determines each style property independently, Stop If True prevents lower matches; visual overlays participate in priority. Incomplete aggregate inputs or unsupported formulas are explicitly reported, not interpreted as complete data.
- Rule manager creates/edits/removes and reorders rules, provides thresholds, colors, rank, formula, icon and value visibility controls, and preserves other represented existing differential style properties. 22 candidate locale catalogs.
- Native SpreadsheetML cfRule/colorScale/dataBar/iconSet/cfvo/dxfId/priority persistence, original no-op byte copy, unchanged semantic source rules and original style graph preserved during cell edits. Native package writer remaps only rules with dxfId.
- Constant/absolute formula references and target ranges rebase with sheet operations; name identity changes rewrite expression references. Complex relative-axis structural rebasing and multi-area relative formulas are guarded, not silently misapplied.
- Historic external color-scale fixture is now a positive native edit/readback test, retaining an independently generated unsupported formula-threshold negative fixture.

## Acceptance and explicit limitations

Seven new focused tests and the prior 15 Sheets format regressions passed (22/22). Independent openpyxl authored seven-rule fixture and readback passed; source unchanged package parts, rule priorities, thresholds, formulas, colors and dxf style preservation verified. Historical external XLSX template corpus passed.
The worker projection is bounded by a 3,000,000-work budget and optional 2-second UI clock, and formula-rule target areas are limited to 4096 cells per worksheet; large sparse whole-axis numeric/visual rules do not enumerate all coordinates. Text duplicate matching is bounded case-insensitive typed matching, excluding blanks/errors; exact Excel locale/coercion semantics are unverified. Formula thresholds, x14 advanced negative/axis data bars and custom icons, other conditional types such as text/date/aboveAverage, relative multi-area and complex relative structural splits remain protected or unsupported. Old binary XLS conditional encoding and advanced PDF/print projection are not implemented. Exact Microsoft Excel execution and native three-platform acceptance remain separate gates.

Final full local check 694/694, TypeScript/architecture and desktop build passed. Real sandboxed four-app Linux smoke passed the seven advanced rule types and actual derived grid visuals, rule editing/priority reordering and independent native XLSX/PPTX save/reopen. No claim of reference Excel equivalence or final three-platform CI.
