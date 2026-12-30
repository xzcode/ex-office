# M52 — Local cube functions and authorized RTD feeds

## Delivered scope

All 355 names in the historical formula checklist are now registered; the
full registry has 489 names (including aliases and modern functions), with
229 native BIFF8 function IDs. The eight CUBE/RTD names use real EX local
providers, not simulated external connections or full Excel provider parity.

### CUBE: workbook-local fact data

Use Name Manager to create a workbook-scoped name beginning with EXCUBE_,
for example EXCUBE_Sales = Facts!$A$1:$C$5. The first row contains dimension
headers (D:Region, D:Product) and measure headers (M:Sales). Subsequent rows
contain literal dimension values and numeric measures. Measures aggregate
matching facts by sum.

Examples:

    =CUBEMEMBER("EXCUBE_Sales","[Region].&[East]","East region")
    =CUBEVALUE("EXCUBE_Sales",A1,"[Measures].[Sales]")
    =CUBESET("EXCUBE_Sales","[Region].Members","Regions",2,"[Measures].[Sales]")
    =CUBESETCOUNT(A3)
    =CUBERANKEDMEMBER("EXCUBE_Sales",A3,1)

Member/set identities are derived independently of display captions.
Bounded tuples, sets, Members enumeration, ordering, distinct members,
slicers and measure aggregation operate on current source data. Optional
EXCUBE_Sales_PROPERTIES and EXCUBE_Sales_KPI workbook-scoped names provide
literal tables with headers Member/Property/Value and Name/Property/Member
respectively. CUBEMEMBERPROPERTY reads the associated property;
CUBEKPIMEMBER resolves a KPI property code (1–6) to the specified member.
Source changes invalidate dependent queries and calculations.

### RTD: explicitly authorized JSON file

Create a dedicated literal cache sheet with headers Topic1, Value (or
Topic1, Topic2, ..., Value for multiple topics). Define the workbook-scoped
name EXRTD_Market over a suitable bounded range, e.g. Cache!$A$1:$B$10.

    =RTD("EXOffice.LocalFeed","","Market","Price")

An example feed:

```json
{"version":1,"name":"Market","topicCount":1,"entries":[{"topics":["Price"],"value":42}]}
```

Use Data > Connect RTD, select the JSON file in the native picker and
explicitly approve the matching cache range. Only the active document
refreshes (approximately every two seconds when eligible); editing,
saving and modal states defer polling. A producer can atomically replace
the authorized file. Each changed snapshot updates its cache as an undoable
transaction, followed by dependent recalculation. Disconnect or close
revokes access and leaves the last valid values in the workbook. Reopening
a workbook never automatically reconnects or restores a filesystem path.

The feed is bounded to 256 KiB, up to 256 entries and 16 topic components.
It admits validated scalar values and rejects ambiguous/duplicate topics,
unsafe paths, incompatible cache layouts, protected cells and overlapping
structures. No renderer-provided path or arbitrary network access is
allowed. Invalid or changed source identity fails closed. The source JSON
file is not modified.

## Validation

- Full local check: 981/981 tests, zero failures, skipped or cancelled.
- Targeted M52 links/CUBE/RTD regression: 11/11; native foreign RTD
  three-argument admission corrected and independently rechecked.
- Independent XlsxWriter/openpyxl native XLSX fixtures and cache reads for
  both date systems, including unsupported foreign formula preservation.
- TypeScript, architecture checks and local build passed.
- Real sandboxed Linux desktop: entered formulas, changed fact data,
  checked ranked member recalculation, approved a real file capability
  (native picker selection supplied by the harness), observed a changed
  file and dependent recalculation, disconnected, saved and reopened
  native XLSX. Final extracted helper rerun passed. The same helper is
  included in packaged acceptance.
- Exact-source Windows/macOS/Linux CI remains an acceptance requirement.

## Compatibility boundaries

This is EX's local provider profile, not Analysis Services, Power Pivot,
a general MDX engine, Excel COM add-in or a remote RTD provider. Excel
cannot execute the EX-specific connection names without an appropriate
provider. Native XLSX formulas and caches are saved without fabricated
connections.xml; unmodified foreign source files are preserved and
unsupported semantic edits fail closed. No new BIFF8 provider support.
The historical 355/355 inventory is coverage of registered names, not
100% Excel compatibility. Full reference Excel execution, broader
argument/locale profiles and modern names beyond that inventory remain
open. No release or version change.

