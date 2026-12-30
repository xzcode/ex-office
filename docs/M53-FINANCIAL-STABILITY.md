# M53 second candidate — stable financial calculations

## Implementation

- IRR and XIRR use bounded bracket expansion in the log-rate coordinate,
  normalized signed balances, and safeguarded secant/bisection. RATE uses
  the same solver with continuous annuity factors, avoiding the fixed
  absolute residual threshold. Zero-rate and invalid guesses are handled
  explicitly. The previous single-root/sign-profile restrictions remain;
  ambiguous multiple-root or degenerate schedules are not assigned guesses.
- NPV and XNPV sum discounted terms with the exact binary64 accumulator.
  Near zero rates, expm1 increments preserve small residuals from opposing
  cash flows. Representable products survive underflow or overflow of the
  discount factor itself. Overflowing individual terms remain guarded.
- PMT selects a present- or future-value expression with nonoverflowing
  lump-sum factors. PV/FV use direct discount or growth factors instead
  of unnecessarily dividing an overflowing future value. NPER uses
  normalized cash flows and log1p near zero. IPMT and PPMT compute
  outstanding balance from remaining payments. CUMIPMT/CUMPRINC use
  stable accumulation. RRI/PDURATION avoid overflow of ratios; MIRR
  uses stable totals with a log-domain fallback.
- Regular and odd-first coupon yields use a price-balance bracket with
  rate-interval convergence rather than returning zero for a small
  price difference. Single/odd-last coupon yield uses a direct difference
  before division. Existing unsupported negative-yield and day-count
  profiles are preserved.
- No additional runtime dependencies or function names. Step/deadline
  and cancellation checks remain in all iterative loops.
- PR #47 Windows packaging failed after the XLSX data was already written:
  the close action occurred before the save handshake finished. The
  candidate includes the corrected helper waiting for a clean title and
  enabled Save button before closing, while retaining save and close
  assertions (c0f6449754a7742e1c906a0960d4e560c83b98a3).

## Evidence

- Existing financial and formula-family regressions, targeted limiting
  cases, typed errors, incremental worker updates, native XLSX/BIFF8 caches.
- Independent 90-digit Python Decimal oracle: 96 annuity cases (PMT, PV,
  FV), 64 irregular-time cash-flow roots and 48 RATE roots, including
  near-zero/negative rates and poor initial guesses.
- Examples: PMT(0.5,2000,100) -> -50; NPER(1E-16,-100,1000)
  approximately 10; IRR([-100,0,121],-0.95) approximately 0.1;
  NPV(0,1E16,1,-1E16) -> 1; tiny positive regular coupon yields are not
  truncated to zero merely by an absolute price tolerance.
- Full local check 987/987, zero failures/skips; typecheck, architecture and build passed. Real sandboxed Linux desktop financial formula input, dependent recalc, native XLSX save and close passed. The same helper is included in packaged acceptance.

## Boundaries

Mathematical precision improvement within the admitted numerical
profiles, not a claim of exact Excel iteration limits, guess selection,
or platform-specific floating-point behavior. Unrepresentable roots or
terms, unbracketed/multiple-root schedules, extreme fractional annuity
profiles and unsupported date/provider semantics remain guarded. Actual
reference Excel and exact-source native platform acceptance remain open.
No public release/version mutation.

