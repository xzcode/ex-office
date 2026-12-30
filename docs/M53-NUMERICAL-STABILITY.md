# M53 first candidate — numerical stability

## Scope and implementation

- Exact binary64 sum accumulator represents finite inputs in units of the
  smallest IEEE-754 subnormal. Bounded integer state grows only with the
  exponent span and logarithm of the number of values; no dense range
  expansion or third-party calculation engine. Round once to nearest-even
  on output. Means divide before rounding, even when the sum overflows.
- Centered, power-of-two normalized online moments preserve small differences
  at large common offsets and avoid overflowing intermediate squares.
  Standard deviation restores the scale after taking the square root.
- Shared paired moments improve covariance, correlation, slope and forecast.
  STEYX accumulates centered regression residuals in a second bounded pass
  instead of subtracting nearly equal squared quantities.
- Overflow-safe interpolation is used for percentile/quartile and aggregate
  median. Stable sum and moment kernels are used for ordinary/conditional
  aggregates, SUMPRODUCT accumulation, A-statistics, database aggregates,
  M52 sample statistics and visible selection statistics.
- Keep all existing sparse traversal, step/deadline/cancellation,
  coercion, typed-error and incremental dependency profiles. No new
  formula names or BIFF8 function IDs.

## Reference cases

- SUM(1E16,1,-1E16) -> 1
- SUM(1E308,1E-300,-1E308) -> 1E-300
- AVERAGE(1E308,1E308) -> 1E308 (intermediate sum is out of range)
- Sample VAR of [1E15,1E15+1,1E15+2,1E15+3] -> 5/3
- STDEVP(-1E200,1E200) -> 1E200; VARP still returns #NUM! when
  its final mathematical result is outside binary64.
- Correlation of large-offset linearly related data remains finite and
  accurate; no unverified extrapolation of an undefined regression.

## Verification

Independent Python Fraction oracle: 250 exact sum/mean samples spanning
binary64 magnitudes, including cancellation, and 100 randomized large-offset
paired samples. Unit tests include round-to-nearest-even and subnormal
rounding, normal/overflow variance and standard deviation, error precedence,
formula family integration, sparse worker updates, selection stats, native
XLSX and BIFF8 caches. Full local check 984/984 (zero failures/skips), typecheck/architecture/build and real sandboxed Linux native grid input, dependent recalculation and XLSX save passed. The native helper is integrated in packaged verification; exact-source three-platform CI remains open.

## Remaining boundaries

This is a mathematical precision improvement on the admitted function
profiles, not proof of Microsoft's platform-specific rounding/cancellation
behavior. Intermediate products retain binary64 multiplication and existing
overflow semantics; scaled moments are not arbitrary-precision statistics.
Other higher moments, multi-variable regression, finance/distribution
algorithms, extreme extrapolation and reference Excel comparisons remain
separate work. Excel OLAP/COM provider compatibility remains open from M52.
No release/version change.

