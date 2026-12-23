# M37 — expanded financial, engineering, math, statistical and calendar functions

Continuation of the existing M32–M36 candidate on PR #32. No dependencies, version or release change.

## Implementation and scope

The single-source M37 registry adds 77 named functions (199 registered names in the complete catalog, including historical aliases). Every new name has a working, bounded calculation implementation and a discoverable parameter schema/example. Two translated function categories (Financial and Engineering) cover all 22 candidate locales.

- Math (23): PI, EXP, LN, LOG, LOG10, SIN/COS/TAN and inverses, SINH/COSH/TANH, DEGREES/RADIANS, FACT, COMBIN, QUOTIENT, GCD, LCM and SUMSQ.
- Financial (12): PMT, PV, FV, NPER, IPMT, PPMT, SLN, SYD, EFFECT, NOMINAL, NPV and IRR. Stable annuity factors use log1p/expm1, with zero-rate and payment timing handling. IRR iteration is bounded and supports conventional single-sign-change cash flows; multi-root profiles are deliberately uncomputed.
- Engineering (17): all twelve directed BIN/OCT/DEC/HEX conversions, including signed ten-character two's-complement representations and optional padding; BITAND/OR/XOR/LSHIFT/RSHIFT with exact 48-bit arithmetic and bounds.
- Statistics (21): AVEDEV, DEVSQ, inclusive/exclusive percentile and quartile families, rank with ties, correlation, covariance, regression slope/intercept, RSQ and forecast. Paired data uses positional alignment and stable online central moments. Sparse single-range aggregations retain bounded enumeration.
- Calendar (4): WEEKNUM, ISOWEEKNUM, NETWORKDAYS and WORKDAY, with numeric date serials in both date systems, default Saturday/Sunday weekends, duplicate holiday exclusion, reversed spans and bounded business-day search. For 1900 dates before 1901, ambiguous date text and exotic calendar profiles, no unsupported result is invented.

The new scalar kernels participate in existing array lifting, typed errors, cancellation/step limits, preview and native calculation caching. The dedicated range path handles numeric collections and positional paired ranges. Future function exchange is limited to known OOXML names. The 42 new admitted BIFF8 built-ins use actual function IDs, fixed/variable arity and reference/array operand classes; non-admitted functions are protected instead of being assigned invented IDs.

## Evidence

M36 CI 51274739533 core/interop, Linux and Windows package checks succeeded; the macOS job was cancelled. M37 targeted tests 85/85: all 77 names have a calculation regression and native XLSX roundtrip; all 42 admitted new BIFF8 functions roundtrip the tested profile. Independent XlsxWriter/openpyxl and xlrd verification passed source-preserving XLSX edits, both date systems, numeric/string caches and independent cross-check of all 42 BIFF8 IDs. Existing 20-case function assistance/wizard/i18n regression and TypeScript/build passed.

The real sandboxed Linux four-app desktop run passed the financial category selector, PMT argument wizard and isolated preview, engineering, percentile, IRR and workday calculations, actual XLSX/PPTX saves and reopen. The initial full suite detected a M33 recursive LAMBDA native-stack regression. M37 dispatch was extracted from the recursive evaluator frame; independent active LAMBDA invocation depth is capped at 64 (or the lower configured depth), and restored in finally blocks. The final M33/M36/M37 focused regression passed 96/96 including the original recursive limit assertion. Final full local check: 664/664 passed, TypeScript/architecture and rebuilt desktop passed, and independent M37 interchange passed again on the corrected evaluator. Exact-source CI retains full interop and all three package gates.

No real Microsoft Excel calculation oracle was executed on the authorized Linux host. Full Excel equivalence, localized function aliases, broader coercion/precision and exceptional finance/statistics profiles, multiple-root IRR, locale date text and the full Office package acceptance gates remain open. Modern/Analysis ToolPak functions not natively encoded in BIFF8 must be saved to supported XLSX rather than silently converted. No global names, formula auditing, volatile clock functions, custom weekend calendars or additional financial/engineering/distribution functions are claimed by this batch.

## Reference contracts

- https://support.microsoft.com/en-us/excel/functions/fv-function
- https://support.microsoft.com/en-us/excel/functions/ipmt-function
- https://support.microsoft.com/en-us/excel/functions/npv-function
- https://support.microsoft.com/en-us/excel/functions/dec2bin-function
- https://support.microsoft.com/en-us/excel/functions/hex2dec-function
- https://support.microsoft.com/en-us/excel/functions/bitlshift-function
- https://support.microsoft.com/en-us/excel/functions/percentile-inc-function
- https://support.microsoft.com/en-us/excel/functions/percentile-exc-function
- https://support.microsoft.com/en-us/excel/functions/quartile-exc-function
- https://support.microsoft.com/en-us/excel/functions/weeknum-function
- https://support.microsoft.com/en-us/excel/functions/networkdays-function
- https://support.microsoft.com/en-us/excel/functions/workday-function
- MS-XLS Ftab; independently checked against xlrd's test-only metadata.
