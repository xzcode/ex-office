# M51 — regional input and number formats

M50 PR #39 exact-source CI 51774414079 passed all three package/installation jobs after retrying the cancelled macOS job. Merged d96549f8700929efed0943b86802cf618bd3f160; M51 branches from the equivalent tested M50 tree f2f982b85f660d00009a477601eb227afe649f72.

## Implemented

- Shared bounded Intl regional number profiles; local digits, decimal and strict primary/secondary grouping, numeric signs and regional percent input, including direction marks at affixes. Raw binary64 input remains deterministic; malformed grouping and unadmitted formats are not guessed.
- Explicit date/time input in preformatted cells or applicable validation context: four-digit-year ISO or regional numeric Gregorian date, 24-hour clock and admitted local AM/PM pattern. Existing date and time formatting, both date systems, numeric serial input, and escaped text remain intact. The regional parser is shared by editing and TSV paste.
- Region-derived explicit ISO currency code preset with native minor-unit count and persistent workbook format. Existing chosen currency remains the same when region changes. Matching ISO code or admitted local symbol can be entered in a cell with that explicit currency; generic text is not automatically converted. No exchange-rate conversion.
- Regional formula lexer accepts selected local numeral system, decimal and sign/percent syntax. Added nine basic aliases each for Spanish and Italian; existing German/French aliases preserved. Localization no longer changes a dotted identifier into a decimal token. Quoted text, sheet names, canonical AST and stored formulas are preserved.
- No added formula function IDs: 409 registered names including aliases, 207 native BIFF8 IDs.

## Verification

48/48 focused regression tests passed, including 22 target locales and seven region variants (including ar-EG-u-nu-arab), locale-specific numbers/percentages/clock/date, strict grouping, aliases, currency preservation, and transactional XLSX/XLS save/reopen. TypeScript and architecture check passed.
Independent XlsxWriter-authored XLSX edits and OpenPyXL/xlrd readback for both date systems passed. XLS legacy fixture is newly authored with admitted cells, not an unsupported full conversion of source print metadata. Desktop build and isolated real sandboxed Linux Electron smoke passed German currency/date/formula entry, canonical native save, then region switch without document status or on-disk mutation. Reproducible with scripts/smoke-m51-regional.mjs; independent native readback added to test:interop.

## Boundaries

No arbitrary locale guessing, automatic currency conversion, two-digit-year inference, non-Gregorian calendar input, or complete Excel localization. Date and time inference is bounded to typed/formatted contexts; General cells may retain ambiguous strings. Explicit numeral system follows selected locale; Arabic default digits can vary with ICU. Localized formula aliases cover only verified subsets; remaining languages retain canonical names. Currency preset uses mapped region codes with explicitly labeled USD fallback for unmapped regions; existing source currency formatting is preserved. Formula evaluation DATEVALUE/VALUE/TEXT remains its existing canonical profile rather than depending on UI region. Actual Excel reference validation, full regression CI and three-platform packaging remain pending. No release/version mutation.

Alias references: https://support.microsoft.com/es-es/excel/functions/sum-function ; https://support.microsoft.com/es-es/excel/functions/average-function ; https://support.microsoft.com/it-it/excel/functions/sum-function ; https://support.microsoft.com/it-it/excel/functions/count-function ; https://support.microsoft.com/it-it/excel/functions/counta-function ; https://support.microsoft.com/it-it/excel/functions/round-function .
