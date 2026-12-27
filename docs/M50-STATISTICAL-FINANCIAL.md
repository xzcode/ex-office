# M50 — statistical distributions and discounted-security functions

M49 exact-source CI 51768991835 passed verification/interop and all three native package/installation jobs; PR #38 merged as ff972edf6285d69432559ac0e8eca65b3e708631. M50 develops independently from the exact accepted M49 tree fe1cc2855615b72586dd541263fa59541986d6ed.

## Implemented

- 28 statistical names across beta, gamma, chi-square, F and Student t distribution/density/CDF/right-tail/inverse families and CONFIDENCE.T, including legacy aliases.
- Eight financial names: DISC, INTRATE, RECEIVED, PRICEDISC, YIELDDISC, TBILLPRICE, TBILLYIELD, TBILLEQ.
- Original bounded regularized beta continued fraction and gamma series/continued fraction; log-domain density, direct tail computation and bounded inverse bracketing. Workbook step budgets are charged on numerical iterations. No scientific runtime dependency.
- Existing 1900/1904 date systems and five admitted year-fraction profiles used for discounted securities; date and numeric argument metadata integrated into existing wizard.
- Ten independently checked BIFF8 built-ins, with native variable arity for BETADIST/BETAINV and native fixed arity for the other eight. Financial add-in names remain XLSX-only.
- 409 registered names including aliases; 207 native BIFF8 function IDs. Updated registry and historical gap inventories.

## Evidence

- TypeScript and architecture checks pass, M48/M49/M50 focused regression 113/113.
- SciPy 1.17.0 independent static numerical oracles for all 28 statistical names and additional tail/high-shape/quantile cases, closed-form financial cases, errors, native save/reopen and 1900/1904 cases.
- Independent XlsxWriter-authored all 36 formula names, openpyxl source/cache readback after edits in both date systems, source-part preservation, xlrd readback of 10 native BIFF8 IDs verified against its Ftab metadata. Included in test:interop.
- Desktop build and isolated real sandboxed Linux grid smoke passed statistical and financial formula entry, dependent recalculation and native XLSX save; same workflow integrated into package acceptance suite.

## Boundaries

Shape range 0.01–10000 and degrees of freedom up to 20000 for admitted numerical profiles; inverse extreme tails below 1e-12, unbounded/nonconverged quantiles and extreme values outside the bracket remain explicitly unsupported. This is not complete Excel numerical parity. Modern and historical aliases retain their documented left/right/two-tail distinctions. Discount-security dates use serial numbers; cross-year actual/actual, unsupported February-end US 30/360 and early 1900 calendar profiles remain protected. TBILLEQ is the short-maturity profile (up to 182 days); longer bills, coupon schedules, bond pricing/yields and other financial functions remain open. Native XLS financial add-in tokens are not admitted. Actual reference Excel and exact-source Windows/macOS/Linux CI remain required; no release/version mutation.

Reference contracts: https://support.microsoft.com/en-us/excel/excel-functions-alphabetical ; https://support.microsoft.com/en-us/excel/financial-functions-reference ; https://support.microsoft.com/en-us/excel/functions/beta-inv-function ; https://support.microsoft.com/en-us/excel/functions/gamma-inv-function ; https://support.microsoft.com/en-us/excel/functions/t-dist-function ; https://support.microsoft.com/en-us/excel/functions/t-inv-2t-function ; https://support.microsoft.com/en-us/excel/functions/f-dist-function ; https://support.microsoft.com/en-us/excel/functions/chisq-inv-function ; https://support.microsoft.com/en-us/excel/functions/tbilleq-function ; https://support.microsoft.com/en-us/excel/functions/disc-function ; https://support.microsoft.com/en-us/excel/functions/pricedisc-function ; https://support.microsoft.com/en-us/excel/functions/received-function .

Final local npm run check passed 921/921 (no failures or skips), TypeScript and architecture checks passed.
