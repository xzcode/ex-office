# M30–M31 — Editor identities and Excel formula workflows

Date: 2026-12-23. Candidate based on merged master `fcb059e1d2431fb04ea24719af33d618e45c1e21`. The owner requested continued Microsoft Office-inspired development, with particular emphasis on formula behavior and assistance. Complete compatibility is the target, not the current acceptance result.

## Published baseline and candidate status

Development preview [v0.1.0-dev.9](https://github.com/xzcode/ex-office/releases/tag/v0.1.0-dev.9) is public. Its packages were built and verified from PR #30's synthetic merge `81fb321f750342f59287b2deb817f62a8702e360`, whose source tree matches the actual merged master `fcb059e1d2431fb04ea24719af33d618e45c1e21`. [Source CI 51027594417](https://github.com/xzcode/ex-office/actions/runs/51027594417) passed core and the three native package jobs; [publication run 51232245450](https://github.com/xzcode/ex-office/actions/runs/51232245450) verified the pinned artifact checksums and published the prerelease. The release tag and package manifests identify the actual tested build source.

M30–M31 changes are a new development candidate. **The public dev.9 installers do not contain these changes.** Package versions and external dependencies have not changed. Do not replace published dev.9 assets with binaries from this working tree or reuse its old CI as new-source evidence. Exact candidate native CI and a separate versioned publication remain necessary before distributing this work as a new preview. Formal Office, language, performance and publisher-trust gates remain open.

## M30 — Visible names for the independent applications

- The compact editor titlebar now displays `EX DOC`, `EX XLS` or `EX PPT` instead of hiding the product label. The home tooltip and accessible label use the corresponding name.
- The About heading, product name, icon and About command label follow the actual independent application identity. The optional suite retains `EX Office` as its application identity.
- macOS uses the actual application identity for its application menu. Startup no longer briefly sets the old display name. The explicit historical profile directory is preserved so this visual correction does not reset user data.
- Windows registers dedicated Open With application names, icon paths, executable commands and supported extensions for the three editors. Existing stable association identifiers and user-selected default applications are preserved.
- `scripts/editor-branding-check.mjs` verifies visible names, icons, version, footer and accessible labels. The checks are called from development-launcher and installed-preview verification. Native macOS bundle display names and Windows association entries have corresponding installation assertions. These checks do not establish that every Windows executable metadata field has been renamed.

## M31 — Function coverage

The canonical function registry now contains **97 names: 62 existing names, 23 additions below and 12 date/time additions**. The count includes compatibility aliases, such as `STDEV` and `STDEV.S`; it is not a count of independently complete Excel features. The function library, completion UI and evaluator share this registry.

| Group | Newly implemented names | Scope |
| --- | --- | --- |
| Logic and choice | `IFNA`, `IFS`, `SWITCH`, `XOR`, `TRUE`, `FALSE`, `CHOOSE` | Scalar conditions and results; explicit error and uncomputed-state handling |
| Information and errors | `NA`, `N`, `T`, `TYPE`, `ERROR.TYPE`, `ISNONTEXT`, `ISEVEN`, `ISODD` | Typed scalar values, seven existing error values, parity after integer truncation |
| Modern lookup | `XLOOKUP`, `XMATCH` | One-dimensional references, scalar results, exact/wildcard and bounded numeric approximate lookup, forward/reverse linear search |
| Statistical aliases | `STDEV.S`, `STDEV.P`, `VAR.S`, `VAR.P` | Existing sample/population algorithms, sparse range traversal and typed coercion rules |
| Conditional extrema | `MAXIFS`, `MINIFS` | Same-shape native ranges, multiple criteria, wildcard criteria, no-match zero and typed numeric results |
| Dates and times | `DATE`, `TIME`, `YEAR`, `MONTH`, `DAY`, `HOUR`, `MINUTE`, `SECOND`, `WEEKDAY`, `DAYS`, `EDATE`, `EOMONTH` | Numeric serials in the workbook's 1900/1904 date system; no implicit locale-dependent date-text parsing |

### Calculation rules and retained protections

`IFNA` handles only a typed `#N/A` error; it does not catch division by zero or the ordinary text `"#N/A"`. It and `IFERROR` preserve an uncomputed or stale input instead of laundering an old cache into a valid result. Selected physical blank arguments follow the documented empty-string handling. `CHOOSE` evaluates the selected value and can supply a selected reference to an aggregate. `XOR` computes parity rather than ordinary OR.

`IFS` and `SWITCH` materialize their supported scalar arguments and select the first matching result. An ordinary error in an unselected result differs from an unsupported operation: the latter keeps the formula uncomputed. Microsoft's help describes result selection but does not provide a complete evaluation-order compatibility guarantee; this implementation has not been certified against an Excel execution corpus.

`XLOOKUP` and `XMATCH` default to exact matching. Wildcards are enabled only by the explicit match mode; `~` escapes wildcard characters. Forward and reverse search retain their corresponding duplicate-match order. Numeric approximate lookup can traverse an unsorted, contiguous numeric vector. Empty returned cells become zero while explicit empty strings retain their string type. The lookup indexes remain sparse; whole-column references do not allocate a full column of blank cells.

The following lookup profiles remain **unsupported**, with source and matching old caches protected: binary search modes `2` and `-2`; dynamic-array or multi-column results; a reference to an empty lookup-value cell; zero/empty-text matching against physical blanks; mixed-type or blank-containing approximate vectors; and locale-dependent approximate text ordering. An omitted XLOOKUP lookup value has the separately implemented documented blank-cell search behavior. This is not complete XLOOKUP/XMATCH compatibility.

`MAXIFS` and `MINIFS` validate equal range shapes and preserve multiple criteria as AND conditions. No matching numeric result returns zero, including all-negative maxima without an accidental zero baseline. A matched physical blank in the extrema result range is explicitly uncomputed pending reference evidence; it is not guessed to be either zero or ignored. Existing `SUMIF`/`AVERAGEIF` implicit range-extension limitations remain unchanged.

The valid four-argument reference form of `INDEX` is explicitly uncomputed while area selection is unsupported. It no longer receives a fabricated `#VALUE!` result merely because the implemented scalar profile accepts only two or three arguments.

### Date systems and worker transport

Date arithmetic is independent of UI language, host locale and host timezone. The original numeric serial remains separate from its displayed number format. The implementation preserves the 1900 fictitious leap-day axis, serial-zero component behavior, the 1904 origin and valid upper bounds. `DATE` normalizes month/day overflow; `TIME` normalizes valid clock overflow; month-offset functions clamp to the supported Gregorian month-end rules. Clock extraction retains the tested binary64 rounding order. These specific edge fixtures include published original Excel-build observations as documented in the test file; they are not locally captured Excel results.

Both ordinary and packed calculation-worker messages now carry `dateSystem`. A date-system change forces a full state transfer and invalidates calculation results even when cell sources are unchanged. Delta updates retain the acknowledged date system. Worker decoders reject an invalid date-system value.

Locale-dependent date strings are deliberately uncomputed. `DAYS` text arguments require DATEVALUE semantics and are not treated as simple numeric strings. No implicit `Date.parse`, system-locale guessing, volatile clock, `TODAY` or `NOW` is introduced.

## Formula assistance

- Function completion works in the formula bar and cell editor. It uses the token at the caret, retains the rest of a nested draft, supports Up/Down selection and Tab insertion, and does not commit a document merely by suggesting or inserting a function.
- The active call shows its signature and current parameter. Parentheses, strings, quoted sheet names, nested calls and the active regional argument separator are handled by the draft scanner.
- The `fx` dialog searches canonical or available regional function names, filters by category, displays syntax and an example, and inserts a function call at the current selection. This is **a function library, not a complete per-argument Function Arguments wizard**; it does not yet evaluate each argument in separate fields.
- F4 and macOS Command+T cycle supported A1 references through relative, absolute and mixed forms. Quoted strings and sheet-name tokens are not rewritten. Full-column/full-row reference cycling is outside this helper's current profile.
- Unsupported functions have an explicit message. The library filters names against the currently supported legacy formula profile when editing XLS. Choosing a name is not a guarantee that every argument form can be saved to that format.
- Escape dismisses assistance before cancelling the draft; IME composition hides assistance. Formula-bar and cell-editor drafts remain synchronized. Actual editing continues to use existing validated cell transactions, undo/redo and source-format protection.
- All 22 candidate UI locale catalogs include the new surrounding controls, messages and scope descriptions. English canonical function/parameter identifiers remain stable. Existing validated regional aliases are used where available; complete localization of all Excel function names is not claimed.

## XLSX and XLS interoperability

`formula-exchange.ts` adds/removes `_xlfn.` only for the known supported future-function call tokens. Quoted text, quoted sheet names and unknown future functions remain untouched. The parser normalizes those known call names for calculation. Native XLSX saves emit the required extension spellings, preserve exact no-edit source bytes and retain unrelated source parts on supported edits. `DAYS` is included in the known future-function set.

The legacy formula map is separate from the calculation registry and contains 75 encodable function names. It uses actual MS-XLS Ftab identifiers and distinguishes fixed-arity `PtgFunc` from variable-arity `PtgFuncVar`. Newly available legacy-compatible functions and date formulas use the existing BIFF8 profile; modern functions and unsupported Analysis ToolPak external calls are not assigned invented identifiers. Supported formula saving requires a representable expression, not only a valid cached scalar result.

Earlier EX Office previews encoded some fixed-arity calls as variable-arity tokens. The historical dev.9 fixture is retained for compatibility: a supported no-edit file remains byte exact, and subsequent supported edits use the corrected current encoding. The writer validates required reference/value/array classes, fixed and variable function arities, logical expression size (1800 bytes), function nesting (8) and operand count (40). It checks every AST branch, including unselected branches, and rejects unsupported computed-reference/array forms and range scalarization. Historical decoding remains accepted only after exact reconstruction of the entire original Workbook stream; changed caches, flags, appended records and additional streams remain rejected. The final 12-case native formula suite covers these boundaries. Broader imported BIFF syntax, arrays, external calls and real Excel recalculation remain separate acceptance work.

The independent interoperability script uses openpyxl as an XLSX producer/reader and xlrd as an XLS reader. It checks native future-function spellings, scalar cache values/types, 1900/1904 records, supported original-source editing and byte preservation of unrelated parts. **Neither library executes Microsoft Excel formulas.** Their successful readback therefore establishes format interoperability for those fixtures, not reference-calculation equivalence.

## Verification record

Final pre-PR validation checkpoint:

| Check | Result and meaning |
| --- | --- |
| Full remote `npm run check` | 504/504 passed, with TypeScript and architecture checks, after the final INDEX reference-form guard |
| Final targeted formula/native-formula cases | 27/27 passed, including 12 native token, limit and historical-byte cases |
| Formula assistance and candidate locale checks | 15/15 passed |
| Desktop build | Passed with the final renderer and worker sources |
| Independent `tests/m31_formula_interop.py` and `tests/sheets_interop.py` | Passed locally/remotely for their XLS/XLSX fixtures, caches, types, dates, styles and source parts; no Microsoft Excel execution |
| M30 initial focused checks | 17 targeted checks and actual four-app Linux branding launch passed in the preceding naming-fix work; not evidence for the final M31 combined source |
| Final real sandboxed Linux four-application smoke | Passed visible identities, prior Writer/Sheets/Slides workflows, new formula assistance and calculations, actual native XLSX/PPTX save and semantic reopen, duplicate launch and independent exit |
| Exact-source Windows/macOS/Linux package and installation CI | Pending for this candidate |
| Reference Microsoft Excel/Word/PowerPoint acceptance | Not run for this candidate; remains open |

Relevant files: `tests/m31-formula-functions.test.ts`, `tests/m31-date-functions.test.ts`, `tests/m31-formula-assistance.test.ts`, `tests/m31-native-formulas.test.ts`, `tests/m31-formula-interop.mjs`, `tests/m31_formula_interop.py`, `scripts/smoke-m31-formulas.mjs`, `scripts/smoke-editor-launchers.mjs` and `scripts/editor-branding-check.mjs`. Development-runtime smoke does not replace the pending three-platform package and installation checks.

## Remaining compatibility work

The 97 registered names do not establish 100% Microsoft Office compatibility. Dynamic arrays and spill semantics, array constants and full array evaluation, `LET`, `LAMBDA`, complete name/structured-reference behavior, binary lookup, remaining mathematical/statistical/financial/engineering functions, complete error diagnostics, reference tracing and step-by-step evaluation, a per-argument wizard, richer regional formula names and date-text parsing still need implementation and reference validation. Writer/Slides feature and rendering acceptance also remain independent requirements.

Next compatibility work should add versioned, reproducible Microsoft Office result fixtures with typed values and errors, including the currently protected profiles, before removing protections or declaring full support. Preserve the original-file, atomic-save, sandbox, offline and six-format gates. Do not change requirement statuses to verified on the strength of a function-name count.

## Reference behavior and format specifications

- Microsoft [Formula AutoComplete](https://support.microsoft.com/en-us/excel/use-formula-autocomplete) and [relative/absolute references](https://support.microsoft.com/en-us/excel/switch-between-relative-and-absolute-references).
- Microsoft [IFNA](https://support.microsoft.com/en-us/excel/functions/ifna-function), [IFERROR](https://support.microsoft.com/en-us/excel/functions/iferror-function), [IFS](https://support.microsoft.com/en-us/excel/functions/ifs-function) and [SWITCH](https://support.microsoft.com/en-us/excel/functions/switch-function).
- Microsoft [XLOOKUP](https://support.microsoft.com/en-us/excel/functions/xlookup-function), [XMATCH](https://support.microsoft.com/en-us/excel/functions/xmatch-function), [MAXIFS](https://support.microsoft.com/en-us/excel/functions/maxifs-function) and [MINIFS](https://support.microsoft.com/en-us/excel/functions/minifs-function).
- Microsoft [DATE](https://support.microsoft.com/en-us/excel/functions/date-function), [TIME](https://support.microsoft.com/en-us/excel/functions/time-function), [DAYS](https://support.microsoft.com/en-us/excel/functions/days-function), [WEEKDAY](https://support.microsoft.com/en-us/excel/functions/weekday-function), [EDATE](https://support.microsoft.com/en-us/excel/functions/edate-function) and [EOMONTH](https://support.microsoft.com/en-us/excel/functions/eomonth-function).
- Microsoft [MS-XLS Ftab](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/00b5dd7d-51ca-4938-b7b7-483fe0e5933b) and [MS-XLS Rgce](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/6cdf7d38-d08c-4e56-bd2f-6c82b8da752e). Date numeric rules also refer to MS-XLS 2.5.65 DateAsNum and MS-OI29500 2.1.1054 TIME, as recorded in the date module.

## PR #31 native focus follow-up

Initial CI [51240554188](https://github.com/xzcode/ex-office/actions/runs/51240554188) passed core, independent interoperability, license and readiness checks. The extracted Linux runtime failed during the existing M25 repeat fill after cancelling its overwrite dialog. Investigation identified an asynchronous dialog-close listener that unconditionally focused the grid and could steal a newer address-field focus.

A deterministic real-runtime regression clicks Cancel, immediately focuses the address field, and then waits for the actual close event. Against the original bundle it failed with `immediate=sheets-address` and `afterClose=sheets-scroll`. The corrected implementation closes/removes the dialog and restores focus synchronously for Cancel, Confirm and Escape; the queued close event only cleans up. The same regression then passed, followed by the complete sandboxed four-application smoke, M31 formulas, actual XLSX/PPTX saves/reopen and independent exit. Existing fill-value, undo/redo and pointer-drag assertions remain. No test sleeps, retries or acceptance relaxation were added. TypeScript and the rebuilt desktop passed. Exact-source package/installation CI must run again for this corrected candidate.

## PR #31 queued-scroll follow-up

CI [51242455715](https://github.com/xzcode/ex-office/actions/runs/51242455715) passed the 504 core tests, independent interoperability, Windows installation lifecycle and Linux installation lifecycle. The extracted macOS app passed the corrected fill flow but failed when the M27 keyboard context menu disappeared after navigation. A real-runtime regression reproduced the cause on the old bundle: scrolling changed the worksheet offset synchronously, the menu opened in the same task, and the subsequently delivered trusted scroll event dismissed it.

The shared menu now snapshots its anchor/ancestor scroll positions when opening. A delayed event with the same position leaves the menu open; genuinely subsequent movement still dismisses it. The regression waits for real trusted scroll events, checks both behaviors, and retains the original actual keyboard invocation, pointer fill and undo/redo checks. The original bundle failed with `visibleImmediately=true`, `trustedScroll=true`, `visibleAfterScroll=false`; the corrected bundle passed both scroll assertions and the complete sandboxed four-application smoke, including M31 assistance, calculations and actual XLSX/PPTX save/reopen. TypeScript, build, helper syntax and diff checks passed. Exact-source three-platform package/installation CI must run again for this corrected candidate; the earlier successful platform runs do not certify the new source.
