# Known gaps: formulas and conditional formatting

Originally consolidated from `FORMULA_GAP_REPORT.md` (April 2026), its
conformity-audit batches and `COND_FORMAT_GAP_REPORT.md`; removed from the tree
but present at commit `06018fb6`. **Reconciled against the code on 2026-10-09 (registry presence plus evaluating each semantic claim)**:
the April report listed items that have since been implemented, and those are
dropped here. The formula function registry (456 names in the full preset) is the
source of truth for what exists — this file records only what is *missing or
deliberately different*. Re-verify an item against the registry/tests before
scheduling work on it.

## Spill recalculation (found by the differential harness, 2026-10-10)

Spill collisions are decided by what the previous version showed (owner decision
Q1, roadmap M1; Excel 16.113.3 probed), so live results equal a reload's. One
bug remains, found with
`npm --workspace @msheet/workbook-runtime run test:harness -- --seeds 1500`
(seeds 1..1500: only 687 fails):

- F3 rare path dependence of the cycle tie-break (seed 687, after a structural
  edit and undo, no spill collision involved): a formula whose circular-ness
  and spill extent depend on each other has no fixed point, and the tie-break
  that freezes it as plain `#CYCLE!` reaches different answers live and on
  reload (live `#CYCLE!`, reload `#SPILL!` for a spill blocked by a formula in
  its range). Not minimized beyond the six steps the harness reports.

## Loading and calculation limits (M1 S4)

Opening a workbook with `resultAgreement: "recompute"` keeps a cell formula that
exceeds a calculation limit as `#CALC!` and counts it in the load report
(`resourceErrors`); strict loading and live commands still reject with
`calculationLimit`. Limit errors that are not inside one cell formula's own budget
still reject the load in both modes: colour-filter format reads, one PivotTable
calculation, a formula's static dependency ordering (`maxDependencyEdges`),
nesting deeper than `maxDynamicDepth`, a filter/Pivot settle loop that needs more
than `maxDynamicDepth` passes, and limits reached through defined-name or
GETPIVOTDATA resolution.

Saving accepts `#CALC!` cells the document already records as resource errors.
Because live commands still reject, a live command that recalculates such a
cell fails after opening: editing one of its precedents, or a workbook rename,
which includes the library's "duplicate". Ordinary edits also recalculate
volatile formulas, so if such a cell is or depends on `NOW`, `TODAY` or `RAND`
(for example `=COUNTIFS(A:A,">"&TODAY())`), every edit is rejected and the
workbook opens but cannot be edited. A stored copy holding a resource error
reloads only in recompute mode, never strictly. msheet never saves an
over-limit formula itself, so this needs a limit or semantics change, or a file
from elsewhere.

## Formula coverage

Verified absent from the full-preset registry (2026-10-09):

- **Lookup/reference:** `GROUPBY`, `PIVOTBY`, `RTD`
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
