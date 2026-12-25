# M47 — second Excel function expansion

Base: M45–M46 PR #36 exact-source CI 51526612126 passed verification, interop and Windows/macOS/Linux native packaging/installation. Merged as 7f10cf38a3023fd7c87f70c6310de656ea7fb267.

## Implemented

The original bounded formula engine now admits 79 new function names, taking the registry from 199 to 278 (aliases are counted as names). Each new name has working scalar/range evaluation and a shared picker/argument schema/example. The Database category has candidate translations in all 22 locales. Native future-function exchange recognizes only the explicitly registered OOXML names.

- Math (24): ACOSH, ASINH, ATANH, COT, ACOT, COTH, ACOTH, SEC, CSC, SECH, CSCH, SQRTPI, FACTDOUBLE, COMBINA, MROUND, CEILING, FLOOR, CEILING.MATH, FLOOR.MATH, CEILING.PRECISE, FLOOR.PRECISE, ISO.CEILING, EVEN, ODD.
- Text (8): CHAR, CODE, CLEAN, PROPER, UNICHAR, UNICODE, CONCAT and TEXTJOIN. Dense positional collection for joins preserves blank fields.
- Statistics (16): GEOMEAN, HARMEAN, SKEW, SKEW.P, KURT, MODE, MODE.SNGL, STANDARDIZE, NORMDIST, NORMSDIST, NORMINV, NORMSINV, NORM.DIST, NORM.S.DIST, NORM.INV, NORM.S.INV. Error/normal functions use original convergent series and continued fractions; inverse searches use tail probabilities and bounded bisection.
- Engineering (6): DELTA, GESTEP, ERF, ERFC, ERF.PRECISE, ERFC.PRECISE.
- Financial (10): DB, DDB, RRI, PDURATION, ISPMT, RATE, FVSCHEDULE, MIRR, XNPV, XIRR. Bounded signed-flow root finding; date and cashflow arrays preserve positional matching.
- Calendar (3): DAYS360, NETWORKDAYS.INTL, WORKDAY.INTL, numeric or seven-character weekend mask, deduplicated holidays and both date systems within the admitted serial-date profile.
- Database (12): DSUM, DCOUNT, DCOUNTA, DAVERAGE, DMIN, DMAX, DPRODUCT, DGET, DSTDEV, DSTDEVP, DVAR, DVARP. Original rectangular evaluation with AND across criteria columns, OR across criteria rows, field index or heading, typed criteria and bounded wildcard matching; DCOUNT/DCOUNTA allow omitted field. Formula-derived criteria are protected rather than evaluated as the wrong relative condition.
- Actual 39 newly admitted BIFF8 function IDs and reference/array/value operands checked against independent xlrd function metadata. Overall 156 encoded names. Newer and add-in functions without a native BIFF8 encoding remain guarded.
- Registry and gap files: docs/excel-function-compatibility.json lists every registered name, category, parameters, native formula spelling and BIFF8 admission. docs/excel-function-gap-checklist.json compares against the historical openpyxl.utils.FORMULAE inventory (355 names; 199 present, 156 gaps) and a curated modern-function backlog. This historical inventory is incomplete for Microsoft 365, not a denominator for complete Excel parity.

## Boundaries

Bounded native calculation is not complete Microsoft Excel equivalence. Legacy CHAR/CODE admit ASCII only (other code pages require explicit locale/encoding). PROPER uses Unicode letter case, not a full Excel locale oracle. Date functions preserve the earlier date-text/early-1900 protection. Finance roots are limited to conventional signs and bounded search; nonconventional schedules, multiple roots and extreme numerical regimes are not guessed. Depreciation period profiles are integer and bounded. Database criteria must match unique header names; formula criteria, nonrectangular criteria and unsupported references remain protected. Precision/coercion edge cases, numeric distribution tails, Excel locale collation, native reference semantics, information/reference/volatile functions, additional statistical distributions, advanced bond/financial and engineering functions remain open. No real Microsoft Excel calculation oracle was run locally. No dependencies or public version change.

## Evidence

83/83 focused tests passed, with one numerical/text result per new name, typed error tests, registry and argument schemas, full 79-name XLSX formula/cache roundtrip and all 39 native legacy IDs exercised. Independent XlsxWriter-authored formula workbooks in both date systems, OpenPyXL formula/cache readback, Python math/statistics numeric comparisons, unchanged package parts, and xlrd BIFF8 values/IDs passed. The existing full check and actual desktop function-picker/native-save acceptance are separate gates.

## Reference contracts

- Microsoft Excel functions alphabetical reference: https://support.microsoft.com/en-us/office/excel-functions-alphabetical-b3944572-255d-4efb-bb96-c6d90033e188
- https://support.microsoft.com/en-us/excel/functions/dsum-function
- https://support.microsoft.com/en-us/excel/functions/dcounta-function
- https://support.microsoft.com/en-us/excel/functions/workday-intl-function
- https://support.microsoft.com/en-gb/excel/functions/networkdays-intl-function
- https://support.microsoft.com/en-us/excel/functions/days360-function
- https://support.microsoft.com/en-us/excel/functions/mirr-function
- https://support.microsoft.com/en-us/excel/functions/xnpv-function
- https://support.microsoft.com/en-us/excel/functions/rri-function
- https://support.microsoft.com/en-us/excel/functions/factdouble-function
- https://support.microsoft.com/en-us/excel/functions/floor-function
- MS-XLS Ftab; independent test-only xlrd metadata.

Final full local check 808/808, TypeScript/architecture and desktop build passed. Independent XLSX/BIFF8 fixture passed again. Completed native four-app sandboxed smoke log confirms M47 category/argument wizard and source recalculation, M34–M45 regression, native XLSX/PPTX save/reopen, M46 actual preview/PDF export, duplicate launch and independent quit. The remote session terminated at its time boundary, but the final on-disk success log was verified; no redundant focused rerun was needed. Exact-source native CI still required.
