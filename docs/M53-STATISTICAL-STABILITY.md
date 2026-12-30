# M53 third candidate — probability tails, sample tests and centered regression

## Scope

- Direct normal log-survival evaluation, central-probability inverse near
  the median and log-tail inverse for subnormal probabilities. ERF
  intervals use tail differences or a bounded narrow-interval integral.
  Confidence intervals evaluate alpha/2 directly in log coordinates.
- Beta and gamma front factors are combined with converged series/fraction
  terms before exponentiation. Student t and F use complementary logistic
  coordinates and log probabilities, retaining finite heavy tails when
  squaring x or forming a ratio would overflow. Positive quantile search
  uses log coordinates over the representable domain; the tested smaller
  inverse-tail bound is now 1e-100 for beta/gamma/chi-square/t/F, instead
  of 1e-12. Unrepresentable quantiles and smaller/unverified shape
  profiles still return unsupported rather than inventing a result.
- Mode-centered binomial weights up to the existing 10,000-trial inverse
  limit; compute the smaller requested tail directly and compare with
  alpha without adding a fixed tolerance. Exact binary64 rational
  comparison resolves ambiguous CDF jumps when the integer bit budget
  permits (32,768 denominator bits). Symmetric median handled exactly.
  Ambiguous out-of-budget cases fail closed. Larger distribution profiles
  retain existing admitted bounds and previous log evaluation.
- Shared exact-mean difference and log-standard-error kernels for
  T.TEST (paired, pooled and Welch), F.TEST and Z.TEST. Compute paired
  differences on a normalized scale, preserve positional pairing, and
  avoid intermediate variance overflow/underflow and rounding each
  sample mean separately. CHISQ.TEST divides before squaring; PROB
  uses exact summation with its existing admission rules.
- LINEST, TREND, LOGEST and GROWTH use independently scaled, centered
  feature and response coordinates throughout QR and prediction.
  Residuals and covariance estimates are computed on that same scale,
  then physical units restored. MMULT sums representable products with
  the exact accumulator. Rank-deficient/collinear and unrepresentable
  statistical-output profiles remain guarded.

## Verification

74 independent scalar references from SciPy 1.17.0, mpmath 1.3.0
(110-digit precision for very small/heavy tails), and Python Fraction
for exact binary64 binomial jumps. Reference values checked in the
committed test; no new runtime or CI scientific-library dependency.
Additional scale-invariance cases at 2^-600 and 2^600; paired differences
that would overflow binary64, sub-ULP sample-mean differences, exact
symmetric median; shifted multi-predictor reference (existing independent
NumPy fit under exact feature translation), spill and dependent edits,
native XLSX/BIFF8 cache and worker snapshot transport. Prior 350 Fraction
and 208 Decimal oracle samples are retained.

The desktop verification helper enters tail quantiles and centered
multi-predictor formulas, checks spill results and dependent recalculation,
changes the source input and verifies native XLSX save/close. Integrated
with packaged native acceptance, which remains required before merging. Full local check: 990/990, zero failures/skips; typecheck, architecture and build passed. Real sandboxed Linux desktop formula input, spill update, dependent recalculation and native XLSX save/close passed.

## Compatibility boundaries

This is mathematical improvement for bounded admitted profiles, not a
claim of complete Excel floating-point, rank-deficiency, locale or
iteration-limit equivalence. Some extreme beta/gamma shape and inverse
profiles remain unsupported. Existing external OLAP/COM compatibility
limitations remain. No function-count, version, release or runtime
dependency change.

