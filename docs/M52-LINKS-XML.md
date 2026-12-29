# M52 — hyperlink navigation, compatible rounding, INFO and offline XML, eighth candidate

Seventh candidate full local regression 967/967 passed. CI 52279740076 verify/Windows/Linux passed; macOS cancelled without an application failure; failed-job retry requested. Preserve preceding exact head while preparing eighth candidate.

- HYPERLINK calculates the label separately from actionable metadata. Direct root formulas resolve local A1/named targets or restricted explicit HTTP(S) URLs; calculated targets are dependency-invalidated. Ctrl/Command-click or Ctrl/Command+Enter follows a link, normal selection and edit retained. No activation on recalc, hidden formula, stale cached result, nested call, external workbook path or unsafe scheme. Desktop IPC checks trusted sender and exact arity, bounded ASCII HTTP(S) grammar and native canonical URL, then requires a default-cancel confirmation showing the actual destination; system browser invocation only after acceptance. 22 UI locales.
- INFO exposes actual Automatic recalculation and documented obsolete memory errors; selection/workbook-global/system/path/release metadata not represented stays unsupported.
- ECMA.CEILING uses the bounded legacy compatible rounding profile; retain its unprefixed name per MS-XLSX function list.
- FILTERXML parses a bounded local XML/XPath subset with element/descendant/attribute/text selectors, positional and attribute equality predicates, ordered vertical array results. DTD, external entities, unsupported processing instructions and malformed documents are rejected. No network/filesystem/XML resolver or new runtime dependency. Namespace and more complex XPath profiles remain unsupported.
- 480 registered names (including aliases), 229 native BIFF8 IDs, including INFO 244 and HYPERLINK 359. Historical registry 346/355, nine remaining (seven CUBE functions, PHONETIC, RTD). No fabricated CUBE or RTD provider.

## Verification

35/35 joint focused regression before final pure-URL refactor; final 18/18 focused links/XML and IPC tests. TypeScript, pure-domain architecture, build, independent XlsxWriter/openpyxl and ElementTree both-date-system formula/cache edits, xlrd native INFO/HYPERLINK readback passed. Actual sandboxed Linux native XML spill, calculated link target edits, keyboard/pointer jumps, external default-cancel/approve native handler (system browser mocked, no real network request), native save passed. Test fixture fixed to avoid XlsxWriter treating a literal XML root named r as rich-text markup and use immutable edited workbook snapshot. Integrated native check into packaged acceptance. No actual reference Excel executable used.

## Boundaries

HTTP(S) profile excludes Unicode/raw unsafe URLs, credentials, external document links, other schemes and ambiguous destinations. INFO other host metadata, namespace XPath, complex XPath functions, uncertain coercion/rounding edges, Excel OLAP/MDX, RTD server and PHONETIC native annotations are not yet represented. Actual Excel parity and exact-source three-platform acceptance remain open. No release/version change.

References: Microsoft HYPERLINK, INFO, FILTERXML and [MS-XLSX] 2.2.3 Functions.

Seventh candidate retry subsequently passed macOS and all exact gates. PR #43 merged as ac49d17e8b8adab8b413d9e8305d95f66804c49a, master tree 349cb2b473acafefb5bc7c68207fa9aaea29cb47 verified; superseded #40–42 closed. This eighth candidate uses that exact merged tree as its remote base.
