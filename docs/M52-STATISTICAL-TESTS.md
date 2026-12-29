# M52 — statistical compatibility, first candidate

Base: M51 PR #40 exact tested source tree 8b2654ad20e609779511ed31856d15349d521bdf. M51 CI 52071607115 passed verify, Linux and Windows; macOS extracted application failed in the M31 function suggestions workflow (suggestion panel remained hidden after entering =SU). Retry of the failed job was triggered. M52 includes a targeted scroll-dismissal fix without treating the suspected scroll race as the confirmed unique macOS cause.

## Implemented

- 12 registered names: PERCENTRANK, PERCENTRANK.INC/EXC, PROB, CHITEST/CHISQ.TEST, FTEST/F.TEST, TTEST/T.TEST and ZTEST/Z.TEST.
- Actual rank interpolation, discrete probability sum, chi-square, two-sided F test, paired/pooled/Welch t tests, one-sided Z test; sample variance uses Welford recurrence. Reuse bounded original distribution kernels, including fractional Welch degrees of freedom and direct tails. Positional collection guards protect paired samples and contingency tables; no scientific runtime dependency.
- Six verified native BIFF8 function IDs and operand classes, canonical XLSX formula exchange, existing function picker/wizard, range dependency invalidation.
- Function assistance stays visible on delayed grid scroll while its input remains focused; position is updated without rebuilding options. It still closes when focus leaves or input is no longer valid. Added deterministic scroll regression to M31 packaged acceptance and M52 native grid check.
- Registry 421 names including aliases, 213 BIFF8 IDs. Historical inventory 295/355 names; this inventory does not cover all modern Excel functions.

## Verification

TypeScript, architecture, 24/24 focused M31/M50/M51/M52 regressions. Independent SciPy 1.17.0 expected values plus documented Excel percent rank/probability examples. Independent XlsxWriter-authored 12-name XLSX fixtures in both date systems, openpyxl formula/cache readback after editing and unrelated part preservation, xlrd readback and six confirmed native BIFF8 IDs passed. Desktop build and real sandboxed Linux grid smoke passed focused completion after scroll, statistical formulas, dependent recalculation and saved source. Same workflow integrated into existing packaged gate.

## Boundaries

Repeated lower-bound interpolation for PERCENTRANK and mixed nonnumeric paired t samples are guarded, not claimed compatible. Bounded collection/degree limits and existing distribution extremes apply. Full Excel reference comparison, remaining statistical/financial/array functions, and three-platform exact-source CI remain open. Linux native success does not certify the macOS issue. No release/version change.

Reference contracts:
- https://support.microsoft.com/en-us/excel/functions/percentrank-inc-function
- https://support.microsoft.com/en-us/excel/functions/percentrank-exc-function
- https://support.microsoft.com/en-us/excel/functions/prob-function
- https://support.microsoft.com/en-us/excel/functions/chisq-test-function
- https://support.microsoft.com/en-us/excel/functions/f-test-function
- https://support.microsoft.com/en-au/excel/functions/t-test-function
- https://support.microsoft.com/en-us/excel/functions/z-test-function
