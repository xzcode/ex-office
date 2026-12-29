# M52 — irregular coupon securities, depreciation and omitted LAMBDA arguments, seventh candidate

Previous fifth/sixth candidate CI 52264323882 and 52268523522 passed verify, Linux and Windows. Both macOS tasks were cancelled, not application failures; sixth candidate failed-job retry requested. Preserve previously tested head and use a separate seventh branch.

## Implementation

- ACCRINT with permanent coupon-date anchor, segmented quasi-coupon accrual, calculation method flag, explicit default par and five day-count basis profiles within the admitted date domain.
- AMORLINC with prorated first accounting period and capped linear depreciation; AMORDEGRC compatibility with the published life coefficient table and rounded ordinary declining-balance periods.
- ODDFPRICE/ODDFYIELD and ODDLPRICE/ODDLYIELD: short/long first/last quasi-coupon schedules, partial first payment, accrued interest and regular discounted cash flows or last-period simple discount; bounded yield inversion. First coupon must align with the maturity anchor, and the supported day-count profiles are 0/1/4.
- ISOMITTED: explicit omitted LAMBDA parameter marker distinct from zero, empty text and blank reference; direct lexical alias and nested LAMBDA forwarding, preserved arity and missing argument source syntax, no runtime eval.
- 476 registered names including aliases, 227 native BIFF8 IDs unchanged. Historical inventory 343/355 names (12 remaining), not the full Microsoft 365 function catalog.

## Verification

15/15 focused M52g, existing finance, lexical and engineering regressions passed. Published Microsoft examples and independently expanded cash-flow/calendar fixtures in both date systems, inverse yield roundtrips and guarded error profiles; native XLSX formula/cache roundtrip with named and immediate LAMBDA. Independent XlsxWriter/openpyxl both-date-system authoring, source edits and price/yield/omission cache readback passed. TypeScript, architecture and desktop build passed. Actual sandboxed Linux native grid entry, seven financial functions, dependent yield recalculation, supplied versus omitted argument and save passed. No actual reference Microsoft Excel executable used.

## Boundaries

Irregular bond actual/360 and actual/365 profiles, February US 30/360 boundary, some inconsistent anchors, negative multi-period first-coupon yield inversion, excessive coupon periods, early 1900 dates, cross-year first accounting period and terminal AMORDEGRC switch rules remain explicitly guarded. ISOMITTED is admitted for direct arguments and lexical aliases; compound missing-value propagation requires separate reference verification. No invented legacy ATP token encoding. Exact-source macOS and complete Excel parity remain open. No release/version change.

References: https://support.microsoft.com/en-us/excel/functions/accrint-function ; https://support.microsoft.com/en-us/excel/functions/amorlinc-function ; https://support.microsoft.com/en-us/excel/functions/amordegrc-function ; https://support.microsoft.com/en-us/excel/functions/oddfprice-function ; https://support.microsoft.com/en-us/excel/functions/oddfyield-function ; https://support.microsoft.com/en-us/excel/functions/oddlprice-function ; https://support.microsoft.com/en-us/excel/functions/oddlyield-function ; https://support.microsoft.com/en-us/excel/functions/isomitted-function .

Full-suite integration initially found the ISOMITTED catalog example started with LAMBDA rather than the named function. Use a direct discoverable ISOMITTED example while retaining the actual optional-LAMBDA workflow tests.
