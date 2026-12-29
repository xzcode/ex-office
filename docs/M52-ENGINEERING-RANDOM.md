# M52 — engineering, formula source and random arrays, fifth candidate

Previous exact-source CI 52262011000 passed verify, but Linux and Windows failed extracting the verified-font artifact because two copyright notices already exist in the checkout. macOS was still queued at the initial inspection. Retrieve the same-run artifact into a clean ignored staging directory; setup:fonts --offline --source-dir validates all staged bytes against the committed manifest, validates existing local resources, installs only missing verified files atomically, and never overwrites tracked notices. Automated isolated synthetic stage test covers coexistence, mismatched and missing staged files. No production or release font files changed.

## Implementation

- BESSELJ, BESSELI, BESSELK, BESSELY: bounded real integer-order Bessel functions using original recurrence power series and composite Gauss-Legendre quadrature for oscillatory and scaled tail integrals, convergence/cancellation guards, parity for signed J/I arguments and strict K/Y domains. No new numerical runtime dependency. 29 independent SciPy binary64 oracle cases from tiny to large amplitudes; Microsoft function syntax and examples checked. Exact Excel rounded numerical approximation is not promised.
- RANDARRAY: optional defaults, rectangular spill, bounded integer or decimal generation, existing workbook volatile recalculation and per-site stable draws during dynamic spill stabilization. F9 native integration; no source cells created for spill children.
- FORMULATEXT: source retrieval rather than calculation, direct and named static range upper-left cell, self-reference without value-cycle, source edit invalidation, protected hidden source returns #N/A. Revision-bound full and packed calculation transport carries only hidden formula coordinates (not worksheet passwords), and changes in effective protection invalidate prior results.
- Registry 455 names including aliases; 217 native BIFF8 IDs unchanged. Historical inventory 324/355 names (31 remaining), not the complete Microsoft 365 catalog.

## Verification

23/23 focused M52e/M52d/M49/worker tests; typecheck, architecture, and build passed. Independent XlsxWriter/openpyxl source and cache validation for all six functions in both date systems, including protected cross-sheet hidden source and RANDARRAY dynamic metadata, passed. Isolated staged font test passed. Actual sandboxed Linux desktop native Bessel, FORMULATEXT, random array spill, F9 and save passed. Integrated native workflow into packaged acceptance.

## Boundaries

Bessel admitted nonzero argument magnitude .01–100 and order 0–32; near-zero cancellation, failed convergence and extreme values are guarded, not invented caches. RANDARRAY large dimensions obey existing calculation/array budgets and fractional bound behavior is a bounded profile; FORMULATEXT does not admit external, dynamic or arbitrary reference expressions. Formula hiding is worksheet protection semantics, not encryption of source files. DBCS byte-oriented and locale-specific width conversion remain open. Actual reference Excel and exact-source platform CI remain required.

References: https://support.microsoft.com/en-us/excel/functions/besselj-function ; https://support.microsoft.com/en-us/excel/functions/besseli-function ; https://support.microsoft.com/en-us/excel/functions/besselk-function ; https://support.microsoft.com/en-us/excel/functions/bessely-function ; https://support.microsoft.com/en-us/excel/functions/formulatext-function ; https://support.microsoft.com/en-gb/excel/functions/randarray-function ; https://dlmf.nist.gov/10.9 ; https://dlmf.nist.gov/10.32 .
