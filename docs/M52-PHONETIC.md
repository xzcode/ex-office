# M52 ninth candidate — stored phonetics

## Implemented
- PHONETIC consumes recorded, validated source annotation runs rather than generating inferred readings. Supported direct, range top-left, defined-name and dynamic-reference evaluation preserves ordinary scalar text semantics; unannotated text returns the text itself.
- Source annotation metadata carries font identity, type, alignment and bounded ordered UTF-16 spans. The calculation worker carries annotations in full and incremental snapshots; annotation-only edits invalidate dependencies.
- Native XLSX imports and saves bounded shared/inline rPh and phoneticPr metadata, retains rich text, remaps annotation font IDs to the preserved style table and keeps original shared-string entries and untouched package parts. Unsupported visible annotation profiles and unsupported annotated source overlays fail closed; legacy XLS conversion cannot discard readings.
- Registry: 481 names, 229 native BIFF8 function IDs, 347/355 historical names. This is not a complete modern Excel function inventory.

## Evidence
- 975/975 full local check, including typecheck and architecture.
- 8/8 focused phonetics and links/XML regression.
- Independent XlsxWriter/openpyxl/ElementTree 1900 and 1904 workbooks: native annotation spans/readings, both shared and inline source forms, font remapping, edited caches and unrelated package preservation passed.
- Real sandboxed Linux desktop smoke passed: imported annotations, actual grid calculation, scalar references, base-text edits with dependent recalc, and native XLSX save/reopen. Exact-source three-platform CI is still required.

## Remaining
No inference/IME reading generation, visible annotation editing, or native BIFF8 phonetic support is claimed. CUBEKPIMEMBER, CUBEMEMBER, CUBEMEMBERPROPERTY, CUBERANKEDMEMBER, CUBESET, CUBESETCOUNT, CUBEVALUE and RTD remain outside the implemented registry. They require real data-provider semantics, explicit authorization, refresh/caching and file-preservation design; no placeholder registration. Reference Excel comparisons and exact-source platform acceptance remain open. No release or version mutation.
