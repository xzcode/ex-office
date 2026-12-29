# M52 — matrix and regression compatibility, second candidate

Base is M52 first candidate exact source tree 962e3c914f9a4cd976c214bb07e04d15025cef5c (PR #41); includes still-open M51 PR #40. M52 first-candidate CI 52209528972 passed verify but all three extracted desktop checks failed at M31 formula commit display timeout after adding the scroll regression. M51 macOS retry was cancelled. This slice restores the prior viewport after explicitly testing focused formula completion during a scroll, then navigates back to U1 to assert the exact committed formula and its calculated value. The original regression and existing undo/redo assertions remain. Isolated real Linux native full M31 workflow passed; exact-source three-platform proof remains mandatory.

## Implementation

- Nine names: MDETERM, MINVERSE, MMULT, MUNIT, FREQUENCY, LINEST, LOGEST, TREND, GROWTH.
- Scaled partial-pivot matrix elimination and inverse, bounded matrix multiplication, identity matrices and binary-search frequency bins with overflow bucket. Runtime array results use the existing spill engine and XLSX dynamic-array metadata. Scalar determinant admitted to native BIFF8 with independently confirmed Ftab ID 163 and array operand class.
- Linear and log-linear regression: single or multiple predictors, optional default x values, optional intercept, row/column orientation and new x prediction arrays; scaled reorthogonalized QR, covariance-derived standard errors and five-row statistics in full-rank nondegenerate profiles. Per-calculation iteration budgets retained. No production scientific library.
- Registry 430 names including aliases, 214 native BIFF8 IDs. Historical inventory 303/355 (52 remaining), not a complete modern Excel inventory.

## Verification

29/29 focused M52 statistical/matrix and earlier dynamic array/spill tests, TypeScript, architecture and build passed. Independent NumPy least-squares/covariance comparison for multi-variable coefficients and statistics, closed-form matrix and prediction fixtures, error guards, spill conflicts and edit/recompute tests. Independent XlsxWriter-authored nine-name XLSX fixture in both date systems, openpyxl formula/dynamic metadata/cache readback after edits, unchanged source package parts and xlrd native determinant readback passed. Actual sandboxed Linux native smoke passed complete M31 formula completion, restored viewport, exact commit/undo/redo, plus all nine new matrix/array/regression functions, read-only derived spill children and native save. Integrated into packaged acceptance.

## Boundaries

Matrix dimensions up to 128; regression up to 10,000 observations and 16 predictors subject to the existing calculation step budget. Near-singular matrices, nonfinite/intermediate extreme determinant profiles, rank-deficient/collinear regressions, perfect-fit/zero residual degrees of freedom for requested statistics, mixed nonnumeric regression data, and unsorted/duplicate frequency bins are not claimed compatible. Native legacy array-returning tokens remain unadmitted (only determinant added). Actual reference Excel evaluation, exact-source all-platform CI and remaining function inventory are open. No release/version change.

References:
- https://support.microsoft.com/en-us/excel/functions/linest-function
- https://support.microsoft.com/en-us/excel/functions/logest-function
- https://support.microsoft.com/en-us/excel/functions/growth-function
- https://support.microsoft.com/en-us/excel/functions/frequency-function
