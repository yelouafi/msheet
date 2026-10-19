# Known gaps: spreadsheet workflows, formulas and conditional formatting

Originally consolidated from `FORMULA_GAP_REPORT.md` (April 2026), its
conformity-audit batches and `COND_FORMAT_GAP_REPORT.md`; removed from the tree
but present at commit `06018fb6`. **Reconciled against the code on 2026-10-09 (registry presence plus evaluating each semantic claim)**:
the April report listed items that have since been implemented, and those are
dropped here. The formula function registry (456 names in the full preset) is the
source of truth for what exists — this file records only what is *missing or
deliberately different*. Re-verify an item against the registry/tests before
scheduling work on it.

## Practical workflow blockers

Verified on `rust` at `9f2683d4` (2026-10-19) using small workbooks in the actual
Chromium app. Ranked by their impact on the tested workflows:

1. **CSV text preservation — interoperability and missing import controls.**
   Importing `00123` produces numeric `123`; `+441234567890` becomes a formula;
   literal `=1+1` becomes a formula displaying `2`. Exporting and reimporting the
   app's own CSV has the same effect on text cells that XLSX imported correctly.
   Automatic interpretation is the current policy, not a delimiter/quoting bug;
   users cannot choose text columns or disable formula interpretation before
   import. Formatting afterwards cannot recover the original text. Use native
   or XLSX exchange when these types matter. An import-as-text or column-type
   choice would address the demonstrated problem.
2. **Unsupported formulas — missing functionality affecting XLSX workflows.**
   `=LET(x,2,x*3)` returns `#NAME?` rather than `6`;
   `=HYPERLINK("https://example.com","Invoice")` returns `#NAME?` rather than a
   linked label. These formulas block dependent models or linked-record lists.
   The full preset was loaded; controls `SUM`, `SUMIFS` and `XLOOKUP` worked.
   Import warnings did not identify the unsupported functions. LET and HYPERLINK
   are also listed in the formula coverage inventory below. Insert-link
   authoring is a manual alternative for individual links, not formula support.

No additional editing, copy/fill, sorting/filtering, formatting or native
persistence correctness defect was reproduced in these bounded scenarios.
No genuinely disruptive latency was observed; that does not override the
separate unresolved WebKit observation in [performance.md](performance.md).
These findings support targeted import controls and formula compatibility work,
not another compiler, storage or scheduler experiment.

See [the small-workbook browser assessment](e2e-testing.md#small-workbook-workflow-assessment)
for retained fixtures, exact reproduction steps, successful controls and limits.

## Loading and calculation limits (M1 S4)

Each cell formula has its own calculation limits. Exceeding them shows `#CALC!`
live, on import and on load; the total cost of formulas never refuses an edit.
Strict loading accepts a recorded `#CALC!` that agrees with recomputation, and
the load report's `resourceErrors` count is informational. Only work outside one
formula's own scope refuses a command with `calculationLimit`.

Remaining gaps, owner-deferred to M3:

- Limits outside a cell formula can still reject a load: colour-filter format
  reads exceeding a single computation's limit, one PivotTable calculation,
  static dependency ordering (`maxDependencyEdges`), nesting deeper than
  `maxDynamicDepth`, defined-name/GETPIVOTDATA resolution, and the filter/Pivot
  settle loop.
- `maxDynamicDepth` depends on evaluation order. A live commit can produce a
  document that strict validation rejects; autosave then fails repeatedly while
  the edit stays committed.
- Long recalculations have no time budget or cancel until M3.

## Native file capacity (M1 encoding)

Native v3 compacts cell lists; large non-cell payloads, including manual Pivot
source snapshots and `automaticRows`, remain plain JSON and are outside M1's
capacity scope (owner Q2). Native files are gzip-compressed v3 JSON, with a
default 64 MiB compressed file cap and a 256 MiB decompressed document cap.
Export checks the document cap before compression; import aborts streaming
decompression when it crosses that cap. A large snapshot can exceed either cap
even when the cell profile fits. IndexedDB stores opaque Uint8Array native
bytes and is required; there is no localStorage fallback. Clipboard envelopes
remain JSON text, with compression explicitly outside this slice. The save fails loudly, the successful edit
stays committed, and the host reports failure and allows retry. Committed edits
save and strictly reopen one million typical cells and 500,000 all-formula cells at the default Node heap. Browser capacity and
one million all-formula cells remain M3-deferred.

## XLSX limits

- A worksheet XML part over 1,000,000 XML tokens (roughly 150k formula cells with cached values) is rejected on import.

## Formula coverage

Verified absent from the full-preset registry (2026-10-09):

- **Lookup/reference:** `GROUPBY`, `PIVOTBY`, `RTD`
- **Formula language (verified 2026-10-12, found by the golden corpus):** `LET`
  (`#NAME?` unknown function); the spill-range operator `A1#` and implicit
  intersection `@` are parse errors. French error names such as `#VALEUR!`
  remain unsupported both as typed literals and in formulas. Typed
  `#GETTING_DATA` remains text, where Excel stores an error value.
- **Statistical:** `AVERAGE.WEIGHTED`, `MARGINOFERROR`
- **Information:** `CELL`, `INFO`, `ISDATE`, `ISEMAIL`, `ISOMITTED`, `SHEETS`, `STOCKHISTORY`
- **Engineering:** `IMLOG`
- **Array:** `ARRAYFORMULA`, `SORTN`
- **Conversion (Sheets-only):** `PERCENT`, `TO_DATE`, `TO_DOLLARS`, `TO_PERCENT`, `TO_PURE_NUMBER`, `TO_TEXT`
- **Text (Sheets-only):** `JOIN`, `SPLIT`, `TRANSLATE`
- **Web/external (none implemented):** `AI`, `DETECTLANGUAGE`, `ENCODEURL`, `FILTERXML`, `GOOGLEFINANCE`, `GOOGLETRANSLATE`, `HYPERLINK`, `IMAGE`, `IMPORTDATA`, `IMPORTFEED`, `IMPORTHTML`, `IMPORTRANGE`, `IMPORTXML`, `ISURL`, `QUERY`, `SPARKLINE`, `WEBSERVICE`

`AREAS`, `AGGREGATE` (function_num 1-19, with hidden/filtered-row handling via
`isRowManuallyHidden`/`isRowFiltered`) and `SUBTOTAL` are implemented. Whether
`SUBTOTAL`/`AGGREGATE` nested-aggregate exclusion matches Excel in every case has
not been re-audited.

### Deliberate exclusions (not debt)

- Legacy byte/DBCS text variants (`LEFTB`, `RIGHTB`, `MIDB`, `LENB`, `FINDB`,
  `SEARCHB`, `REPLACEB`, `ASC`, `DBCS`, `PHONETIC`); Excel code-page fidelity for
  `CHAR`/`CODE` (JS/Unicode behavior is accepted).
- Formulas that depend on rendering/layout (font metrics, row heights, viewport).
- Cube/add-in functions and Google operator pseudo-functions.
- `CHOOSE` with array-valued `index_num` (broadcast form).
- Where Excel and Google Sheets differ, follow Excel.
- Locale-sensitive parsing/formatting may infer from browser `Intl`, as long as
  users can override date order etc.

### Known semantic divergences

Each item below was re-checked on 2026-10-09 by evaluating it against the full
preset (not just checking registry presence). Items the April report listed that
no longer reproduce were dropped: `POWER` overflow (now `#NUM!`), `TIME` upper
bound (>= 32768 gives `#NUM!`), `SERIESSUM` array/range coefficients,
`XLOOKUP(,...)` parsing, R1C1 `INDIRECT`, `AGGREGATE` function numbers and
hidden/filtered rows. Claims that could not be confirmed either way (`ISEVEN`/
`ISODD` coercions, `ARABIC` strictness, `IF`/`IFERROR` eager evaluation, mixed-
type approximate-lookup ordering) were also dropped — re-audit against Excel
before listing them again.

- **Observed msheet behavior; expected Excel result needs verification:** the
  `^` operator overflows to `#VALUE!` (`=10^1000`) while `POWER` returns `#NUM!`
  (the inconsistency between the two is confirmed; that Excel returns `#NUM!`
  for `^` is from memory). `TIME` with a negative argument returns `#VALUE!`
  (`=TIME(-1,0,0)`); Excel's documented/actual result (believed `#NUM!`) has not
  been checked. Neither behavior is asserted by a test.
- `CODE` returns UTF-16 code units (`CODE("€")` is 8364, not Windows-1252's 128).
- `REGEX*` functions run on a JavaScript `RegExp` (text pack), not PCRE2.
- Broadcast lifting is deliberately not applied to array/reference-returning
  helpers (`TEXTSPLIT`, `XLOOKUP`, `OFFSET`, `INDEX`, `SEQUENCE`, `TAKE`, `DROP`,
  `SORT`, `SORTBY`, `UNIQUE`, `EXPAND`, `TOCOL`, `TOROW`, ...); e.g.
  `=TAKE({1,2,3},1,{1,2})` is `#VALUE!`. Scalar helpers like `LEN` do lift over
  arrays. Pending a nested-array/variable-shape composition policy.
- `VALUE`/`DATEVALUE`/`TIMEVALUE` depend on locale policy rather than literal Excel
  parity.

Testing note: function behavior tests live in the owning
`packages/formula-pack-*/src/__tests__` package (see the pack's own tests).

## Conditional formatting

Covered: value comparisons, text, blanks, errors, duplicate/unique, top/bottom,
above/below average, formula rules, color scales, data bars; priority, overlap,
localization, copy/paste, and structural-edit rewriting of formulas and ranges.

Icon sets are implemented (evaluator, renderer, tests).

Still missing (verified: `CONDITIONAL_FORMAT_KEYS` has no border key; the average
operators are only above/below/at-or-above/at-or-below):

1. Border output in regular rules (needs model + overlay rendering).
2. Standard-deviation average rules (extend the existing average lane; the XLSX
   codec already knows the attribute).

Divergences from Excel to decide on: `stopIfTrue` is stored and honored for any rule type, including data
bar/color scale/icon set rules (Excel disallows it for those); alignment/wrap outputs are an
intentional extension; data-bar customization is a deliberate subset. XLSX
mapping of these is covered in `docs/xlsx-compatibility.md`.
