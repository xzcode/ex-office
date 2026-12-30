# M53 fourth candidate — calendar text, decimal and search boundaries

## Scope

- A shared dependency-free calendar-to-serial primitive and an explicit
  formula date/time grammar. Complete ISO dates or English day-month-year
  dates with four-digit years, optional 24-hour or AM/PM clocks, and the
  existing millisecond profile. DATEVALUE discards the clock; TIMEVALUE
  discards the date; VALUE retains both. Canonical complete date texts
  are admitted by date components, DAYS, EDATE/EOMONTH and the bounded
  weekday/workday/calendar helpers. Both native date systems and the
  1900 fictitious leap day are retained. Numeric date coercion and clock
  extraction rounding stay unchanged. Unknown regional orders,
  two-digit/omitted years, time zones, date-only TIMEVALUE, unverified
  Actual/Actual and financial date profiles remain explicitly guarded.
- ROUND, ROUNDUP, ROUNDDOWN and TRUNC round the shortest round-trip
  decimal spelling with bounded integer arithmetic rather than an
  intermediate power-of-ten multiplication or x+0.5. This retains
  already integral large binary64 values and handles representable
  subnormal decimal places. FIXED/DOLLAR negative-place rounding
  shares this kernel. This is a mathematical decimal profile, not a
  claim of exact Excel 15-digit intermediate arithmetic.
- VALUE/NUMBERVALUE and ordinary/regional numeric cell input shift
  canonical decimal exponents before the binary64 conversion, preventing
  premature overflow or underflow in percent scaling. Respect explicit
  separators, first-character separator selection, ignored spaces and
  repeated trailing percent signs. Group separators within a fraction
  or scientific exponent are rejected. Keep canonical en-US defaults for
  formula evaluation until calculation-locale metadata is supported.
  Multi-percent suffix scanning is linear and bounded by cell text.
- FIND/SEARCH/FINDB/SEARCHB use ordered wildcard segments, linear KMP
  literal search and bounded Shift-And masks for mixed question-mark
  segments. Longer mixed patterns retain explicit charged comparisons.
  All scanning and comparisons charge the existing step budget. No
  regex execution, repeated suffix allocations, or unbounded search.
  Preserve code-point coordinates and the existing ASCII-only DBCS
  profile. Criteria/lookup full-string wildcard semantics are unchanged.

## Evidence

Microsoft's published behavior references:
- https://support.microsoft.com/en-us/excel/functions/datevalue-function
- https://support.microsoft.com/en-us/excel/functions/timevalue-function
- https://support.microsoft.com/en-us/excel/functions/numbervalue-function
- https://support.microsoft.com/en-us/excel/functions/search-function
- https://support.microsoft.com/en-us/excel/functions/round-function
- https://support.microsoft.com/en-us/excel/functions/roundup-function
- https://support.microsoft.com/en-us/excel/functions/rounddown-function

Independent Python standard-library oracle: 200 rounding inputs
(three rounding modes each), 160 decimal conversions, 120 complete
calendar/clock cases across both date systems, and 300 randomized
substring/wildcard cases, for 780 independent fixture groups. Decimal
uses the shortest round-trip input spelling; datetime verifies actual
Gregorian dates and the serial origin; small generated wildcard cases
are independently evaluated by escaped regular expressions. The
production implementation never executes user-supplied regexes.
Targeted tests include published DATEVALUE/TIMEVALUE examples, invalid
and ambiguous values, exact rounding boundaries, 30,001-character
wildcard and repetitive literal searches within a 200,000-step budget,
worker delta updates and native XLS/XLSX source/cache preservation.

The packaged native helper enters real formula cells, checks complete
calendar/clock text, extreme rounding and repeated percentages, searches
a long stored string, edits the source date, verifies dependent
recalculation and native XLSX save/close. Full local check: 994/994, zero failures/skips; typecheck, architecture and build passed. Real sandboxed Linux desktop formula input, long-text search, date edit/dependent recalculation and native XLSX save/close passed.

## Boundaries

No new formula names, BIFF8 IDs, runtime dependencies, version or
release change. Full reference Excel execution, workbook-persisted
calculation locale, text compatibility-version/case-collation, DBCS,
unsupported day-count/date profiles and external OLAP/COM providers
remain separate compatibility work. Mathematical extreme-number
results are not a claim of actual Excel acceptance of all such inputs.

