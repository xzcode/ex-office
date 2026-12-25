# M48 — third Excel function expansion

Base: M47 PR #37, e226d5de40d856f710318a93d4d1d396d8bfbe7e. Its exact-source CI 51738230354 failed M38 independent name interoperability: introducing the RATE builtin caused the existing scoped Rate constants to be rejected. Static imported named constants and absolute rectangles now retain bare-name scope independently of builtin call syntax. New authored builtin-name collisions, table-name conflicts and ambiguous callable/compound names remain protected. The original external M38 Rate fixture now passes without changing its source names. M47–M48 remain on PR #37 until the full matrix succeeds.

## Implemented

- 89 new registered functions (367 total, including compatibility aliases); 41 new independently checked BIFF8 function IDs (197 total).
- Reference and information (10): ROW, COLUMN, ROWS, COLUMNS, AREAS, ADDRESS, ISREF, ISFORMULA, SHEET, SHEETS. Coordinate and static reference metadata are evaluated without dereferencing the cell's value; actual rectangular ROW/COLUMN/ISFORMULA results use the existing array path. Formula metadata changes invalidate dependent results.
- Text (6): VALUE, NUMBERVALUE, FIXED, TEXT, TEXTBEFORE, TEXTAFTER; explicit bounded number and format profiles, delimiter occurrence and fallback.
- Calendar (4): ISO DATEVALUE, canonical 24-hour TIMEVALUE, DATEDIF and YEARFRAC with guarded day-count profiles.
- Math (9): PERMUT, PERMUTATIONA, ROMAN, ARABIC, MULTINOMIAL, SERIESSUM and three positional paired sum families.
- Statistics (34): text/Boolean-aware aggregates, sample/population variance and deviation, TRIMMEAN, STEYX, FISHER and FISHERINV, binomial mass/CDF/inverse, Poisson, exponential, Weibull, lognormal, normal confidence intervals, gamma/log-gamma, negative binomial and hypergeometric, including their admitted modern aliases. Bounded log-sum-exp and iteration-budgeted original kernels.
- Engineering (22): CONVERT with represented SI/imperial/time/temperature/energy/data/area/volume and other units, decimal/binary prefixes; 21 real/imaginary/complex formatting, arithmetic and transcendental functions, including signed i/j suffixes and collection sum/product.
- Financial (4): DOLLARDE, DOLLARFR, CUMIPMT and CUMPRINC using the existing independent amortization kernels.
- Shared picker, argument fields, examples, modern formula exchange and native BIFF8 operand classes. No additional production dependencies.
- Updated machine-readable compatibility inventory and comparison checklist. Historical openpyxl inventory: 265 of 355 names present, 90 absent; the historical comparison excludes many newer Microsoft 365 functions and is not an overall parity percentage.

## Boundaries

Static single rectangles, bounded array metadata and current workbook sheets only; dynamic references (INDIRECT, OFFSET), 3-D/union references, reference-returning expressions, external workbooks, FORMULATEXT protection-aware transport and volatile clocks/randomness are not introduced. Existing scoped static names may coexist with builtin calls; new authoring and ambiguous callable names remain restricted. Date text is ISO/canonical only, DATEDIF MD/YD and unverified YEARFRAC cross-year actual/actual or February basis-0 boundaries remain uncomputed. TEXT/FIXED/VALUE use a bounded canonical English format profile; locale-specific currency/number/date formats, nonclassical Roman forms, unusual delimiter semantics and complex unit/precision edges are not asserted to have complete Excel equivalence. CONVERT admits a documented subset of known units, not every Excel conversion. Statistical distribution tails and large parameters remain bounded; debt calculation requires the admitted period/rate domain. Actual Microsoft Excel comparison remains open; native legacy encoding applies to admitted argument forms only. No public version/release mutation.

## Evidence

95 M48 cases (89 named result cases plus five profile/metadata/native checks and the M47 Rate regression) and the combined M38/M47/M48 targeted suite 185/185 passed. Independent M38 and M47 producer readback passed after the name fix; independent M48 XlsxWriter/OpenPyXL/xlrd corpus passed both date systems, native formula/cache readback, reference metadata, numeric/text/complex values, preservation of unrelated source parts and all 41 added BIFF8 IDs. All new names have native XLSX result regressions, not merely registry entries.

## Reference contracts

- Microsoft Support, Excel functions alphabetical reference: https://support.microsoft.com/en-us/excel/excel-functions-alphabetical
- https://support.microsoft.com/en-us/excel/functions/yearfrac-function
- https://support.microsoft.com/en-us/excel/functions/numbervalue-function
- https://support.microsoft.com/en-gb/excel/functions/textbefore-function
- https://support.microsoft.com/en-us/excel/functions/textafter-function
- https://support.microsoft.com/en-us/excel/functions/convert-function
- https://support.microsoft.com/en-us/excel/functions/cumipmt-function
- https://support.microsoft.com/en-us/excel/functions/cumprinc-function
- MS-XLS Ftab; independently verified with xlrd metadata.

Full local regression 903/903 passed before the final small-binomial precision correction. Real desktop output exposed a one-last-digit log-gamma cancellation in BINOM.DIST(2,4,0.5,FALSE); the kernel now evaluates small coefficients directly and retains the log-tail path for larger/underflow-prone arguments. Exact result regression added. Final M48 focused suite 95/95, independent interop, desktop build, actual sandboxed EX XLS CONVERT argument wizard, ROW/COLUMN/ISFORMULA metadata and recalculation, distribution/text/complex output and native XLSX save/reopen all passed. Integrated four-app/packaged tests now call the same new M48 workflow, but the full four-app suite was not rerun locally after the precision correction. Exact-source CI remains mandatory.
