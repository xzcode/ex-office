# M52 — coupon, bond, interest-at-maturity and depreciation, third candidate

M52 second candidate exact-source CI 52211320016 passed verification and Linux/macOS native packaging and installation. Windows failed before application validation in setup:fonts, HTTP 503 for NotoNaskhArabic-Regular.ttf. Retried Windows job also failed at HTTP 503 for NotoSansCJKsc-Regular.otf. Keep M51 and M52 unmerged pending all platform acceptance. This third candidate adds bounded retries (four attempts, transient HTTP 408/429/5xx or interrupted transport/stream, 1/2/4-second backoff) to existing pinned-resource setup; URL restrictions, byte limit, SHA-256 checks, fail-closed existing-file behavior, and atomic installation remain unchanged. An isolated mock 503-then-success and hash-mismatch test passed; existing actual font resources verified.

## Implementation

- 14 new names: six regular COUP schedule functions, PRICE, YIELD, DURATION, MDURATION, ACCRINTM, PRICEMAT, YIELDMAT and VDB. 444 registry names, 215 BIFF8 IDs (VDB Ftab 222 newly admitted).
- Maturity-anchored dates and month-end behavior, annual/semiannual/quarterly schedule, five day-count basis profiles, exact coupon dates, simple single-coupon valuation and discounted multi-coupon cash flows, bounded yield inversion, duration and modified duration.
- Interest at maturity uses bounded day-count profiles; VDB supports integer-life period ranges, admitted fractional endpoints and optional switch-to-straight-line behavior. No locale-dependent date parser or production financial library.
- Function catalog, wizard field types/defaults, canonical formula exchange, XLSX formula/caches and existing dependency recalculation integrated. Add-in coupon/bond functions are not assigned fabricated BIFF8 IDs.

## Evidence

22/22 focused M50/M52 finance/statistical/matrix regressions, TypeScript, architecture and desktop build passed. Microsoft published reference examples, independent cash-flow/calendar and depreciation fixtures, both workbook date systems, invalid domain and guarded-profile checks. Independent XlsxWriter-authored all 14 names, openpyxl source and edited price/yield caches, preservation of unrelated package parts and xlrd VDB readback passed. Actual sandboxed Linux Electron finance entry/price-yield dependency recalculation/COUPDAYS/VDB/ACCRINTM/native save passed; integrated into packaged acceptance. Font setup existing pinned resources and isolated simulated transient error/integrity rejection passed. No actual Microsoft Excel executable was used.

## Boundaries

Regular coupons only; odd first/last coupon periods and full ACCRINT remain open. Early 1900 dates, US 30/360 February-end and inconsistent day-count adjustments, some cross-year actual/actual profiles for interest-at-maturity, multi-coupon negative yield, excessive coupon count and extreme numerical profiles explicitly guarded. VDB life is integral and bounded; fractional start with automatic switching is not admitted. Native legacy financial add-in records are not yet supported. Actual reference Excel and exact-source three-platform CI remain required. No release/version mutation.

Reference contracts: https://support.microsoft.com/en-us/excel/functions/price-function ; https://support.microsoft.com/en-us/excel/functions/yield-function ; https://support.microsoft.com/en-us/excel/functions/duration-function ; https://support.microsoft.com/en-us/excel/functions/coupdays-function ; https://support.microsoft.com/en-us/excel/functions/accrintm-function ; https://support.microsoft.com/en-us/excel/functions/pricemat-function ; https://support.microsoft.com/en-us/excel/functions/yieldmat-function ; https://support.microsoft.com/en-us/excel/functions/vdb-function .
