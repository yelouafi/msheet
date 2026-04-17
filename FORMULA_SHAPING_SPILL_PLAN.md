# Formula Shaping / Spill Plan

Generated: 2026-04-17

## Scope

- Goal: turn the next shaping/spill batch from [`FORMULA_GAP_REPORT.md`](/Users/yelouafi/cod/demos/msheet/FORMULA_GAP_REPORT.md:1) into an engine-first implementation plan.
- Semantics choice for this batch: Excel.
- Initial target set: `FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `TAKE`, `DROP`, `CHOOSECOLS`, `CHOOSEROWS`.
- Priority: build the dynamic-array / spill platform once, then layer the individual functions on top.

## Status

- Completed foundation slice:
  - widened formula result typing to support scalar, reference, and computed array results
  - added `#SPILL!`
  - added Excel-style spill projection from the formula anchor
  - added spill anchor / child metadata for derived spill cells
  - made edit / clear flows resolve spill children back to the anchor cell
  - added initial stabilization for formulas that reference spill children
  - validated the first spill harness with `INDEX(...,0,...)`
- Lookup status changed because of that foundation:
  - `CHOOSE` is now treated as full for reference-return semantics
  - `INDEX` is now treated as full for whole-row / whole-column spill-at-anchor behavior
- Completed simple shape slice:
  - implemented `TAKE`, `DROP`, `CHOOSECOLS`, and `CHOOSEROWS`
  - added `#CALC!` for empty `TAKE` / `DROP` array results
  - taught downstream helpers such as `ROWS`, `COLUMNS`, `VLOOKUP`, and `HLOOKUP` to consume computed arrays where needed
  - validated computed-array evaluator coverage plus anchor-spill engine coverage for each shipped shaping function
  - left one parser follow-up: omitted-argument forms such as `TAKE(A1:C3,,2)` and `DROP(A1:C3,,2)` are still unsupported
- Completed computed-order slice:
  - implemented `SORT`, `SORTBY`, and `UNIQUE`
  - matched the intended Excel-style defaults for `SORT` row-vs-column orientation, `SORTBY` multi-key ordering, and `UNIQUE` `exactly_once`
  - kept ordering stable for ties by preserving original source order as the final tiebreaker
  - validated evaluator coverage plus anchor-spill engine coverage for ordering and dedupe semantics
- Next slice:
  - `FILTER`

## Concept

### Scalar functions vs shaping functions

- Most implemented functions today are scalar at the grid boundary: one formula cell produces one stored cell value.
- Shaping functions transform a 2D input into another 2D result by filtering, sorting, deduping, slicing, or selecting rows/columns.
- Spill is the grid behavior for those functions: the formula result starts at the anchor cell and occupies the neighboring cells automatically.

### Two different requirements

1. Internal array semantics
   Downstream functions must be able to consume multi-cell results in memory, even when the final formula result is scalar.
   Example: `SUM(TAKE(FILTER(A1:B10, C1:C10="x"), 3))`
2. Grid spill semantics
   A final multi-cell result must project into the sheet from the formula anchor and keep that footprint in sync as inputs change.

`msheet` now has the first real dynamic-array foundation in place: non-scalar formula results can project into the grid from the anchor cell, while downstream functions can still consume multi-cell results in memory.

## Remaining engine blockers

### 1. Array-aware expression evaluation is still missing

- A raw range used as an expression still evaluates to `#VALUE!`.
- Coercion rules for array-like values still mostly use top-left or 1x1 semantics.
- That remains the main blocker for Excel-style `FILTER` predicates such as `B2:B10="x"`.

Relevant code:

- [`src/engine/formula/evaluator.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/evaluator.ts:1)
- [`src/engine/formula/coercion.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/coercion.ts:1)

### 2. Predicate-based shaping is still missing

- The engine now has `FormulaArrayValue` and spill projection support.
- The remaining work is now function-layer behavior rather than the absence of a spill carrier.
- The easiest slice is no longer missing: `TAKE`, `DROP`, `CHOOSECOLS`, and `CHOOSEROWS` are implemented on top of that platform.
- The computed-order slice is no longer missing either: `SORT`, `SORTBY`, and `UNIQUE` now run on top of that same platform.
- The remaining target function for this batch is now `FILTER`.
- There is still one adjacent parser gap for the shipped slice: omitted-argument `TAKE` / `DROP` forms are not yet accepted.

Relevant code:

- [`src/engine/formula/reference-value.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/reference-value.ts:4)
- [`src/engine/formula/function-groups/lookup.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/lookup.ts:1)

### 3. Spill dependency modeling is working, but still conservative

- Recalc now stabilizes spill-child dependencies by rebuilding and re-running when spill aliases change.
- That is good enough for the first slice, but it is not yet a dedicated spill-ownership dependency model.
- We may eventually want something more explicit than the current stabilization pass, especially as computed array functions become more common.

Relevant code:

- [`src/engine/recalc.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/recalc.ts:1)
- [`src/engine/spill.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/spill.ts:1)

### 4. Cross-cutting UI behavior still needs broader validation as new functions land

- The first slice makes spill children look like derived cells in `sheet.cells`, which keeps existing rendering paths working.
- That is intentionally conservative, but future shaping functions should still be validated carefully against:
  - selection behavior
  - clipboard flows
  - formatting preservation
  - merged-cell interactions
  - display/layout assumptions in the UI

Relevant code:

- [`src/engine/SpreadsheetEngine.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/SpreadsheetEngine.ts:539)
- [`src/engine/SpreadsheetSession.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/SpreadsheetSession.ts:1)
- [`src/store/selectors.ts`](/Users/yelouafi/cod/demos/msheet/src/store/selectors.ts:1)

## Implementation order

### Phase 0: lock target semantics

Status: complete.

- The shaping/spill batch now follows Excel semantics when Excel and Google Sheets differ.
- The supported argument surface still needs to be pinned per function as we implement them, but the vendor direction is no longer open.

Decisions to pin early:

- `FILTER`
  - one include mask only, or multiple masks like Sheets
  - empty-result behavior
- `SORT`
  - default sort orientation
  - support for row-wise sorting in v1 or not
- `SORTBY`
  - number of sort key arrays supported in v1
- `UNIQUE`
  - row-wise dedupe only in v1
  - whether to support `exactly_once`
- `TAKE` / `DROP`
  - negative counts supported in v1
- `CHOOSECOLS` / `CHOOSEROWS`
  - duplicate indices and reordered indices

### Phase 1: formalize formula result types

Status: complete.

The engine now has a proper formula result union instead of relying on `CellValue` plus casts.

Suggested shape:

- `FormulaScalarValue = CellValue`
- `FormulaReferenceValue`
  Contiguous sheet-backed range with source coordinates
- `FormulaArrayValue`
  Computed 2D array without requiring source coordinates
- `FormulaResult = FormulaScalarValue | FormulaReferenceValue | FormulaArrayValue`

Delivered:

- Keep existing `CHOOSE` / `INDEX` reference-return behavior working cleanly.
- Give shaping functions a natural computed-array return type once they are implemented.
- Stop forcing array-return behavior through reference-only abstractions.

### Phase 2: build spill projection in recalc

Status: complete for the first Excel-style foundation slice.

Recalc now projects final array/reference results into the grid instead of scalarizing them immediately.

Delivered:

- Add `ErrorType.SPILL`
- Add engine-owned spill metadata keyed by anchor cell
- Before recomputing an anchor formula:
  - clear its previous spill footprint
  - evaluate the formula result
  - compute the target rectangle
  - detect blockers such as:
    - existing authored cells
    - merges
    - possibly protected engine-owned states we add later
  - either:
    - store `#SPILL!` at the anchor, or
    - project the result into the spill footprint

Delivered engine access changes:

- `getCellValue()` and `getRangeValues()` must be able to read spill children
- `getCellData()` must surface derived child values for rendering and tests
- clear/edit/paste operations hitting a spill child should resolve to the anchor instead of silently treating it as a normal authored cell

Design preference:

- Keep spill children derived, not persisted as normal user-authored cells
- Avoid storing synthetic `input` strings in spill children

### Phase 3: add array-aware expression evaluation

Status: next foundation gap.

This is the main prerequisite for `FILTER`.

Teach the evaluator to lift selected operators over arrays:

- comparisons first:
  - `=`
  - `<>`
  - `>`
  - `>=`
  - `<`
  - `<=`
- arithmetic later if needed for the broader dynamic-array roadmap

Suggested v1 rules:

- scalar vs array: apply element-wise
- array vs array: require matching shapes
- mismatched shapes: return an error
- keep broadcasting rules intentionally minimal in v1

This allows formulas like:

- `A1:A5="x"`
- `B1:B5>0`
- `FILTER(A1:C5, B1:B5="x")`

### Phase 4: implement the easiest shaping functions first

Status: complete.

These validate the spill platform with the least evaluator complexity.

Delivered:

- `TAKE`
- `DROP`
- `CHOOSECOLS`
- `CHOOSEROWS`
- computed-array return paths for those functions on top of `FormulaArrayValue`
- negative counts for `TAKE` / `DROP`
- reordered / duplicate / negative-from-end indices for `CHOOSECOLS` / `CHOOSEROWS`
- `#CALC!` for empty `TAKE` / `DROP` results
- evaluator and engine spill coverage for each function

Remaining caveat:

- parser-level omitted-argument forms such as `TAKE(A1:C3,,2)` and `DROP(A1:C3,,2)` still need follow-up support

Why first:

- Mostly pure shape/slice logic
- Great for validating:
  - result typing
  - spill-at-anchor
  - blocked spill detection
  - spill resize behavior

### Phase 5: implement computed-order functions

Status: complete.

Delivered:

- `SORT`
- `SORTBY`
- `UNIQUE`
- Excel-style defaults for `SORT` sort index / sort order / `by_col`
- multi-key `SORTBY` ordering with per-key sort directions
- row-wise and column-wise `UNIQUE` dedupe plus `exactly_once`
- stable tie handling by preserving source order after explicit sort criteria
- evaluator and engine spill coverage for each function

Why this worked well:

- They needed real computed arrays rather than source-backed references
- They validated non-reference ordering and dedupe semantics without yet requiring array-lifted boolean predicates

### Phase 6: implement `FILTER` last in this batch

Status: next implementation slice after Phase 3.

`FILTER` should be last because it depends on both:

- computed array output
- array-aware predicate evaluation

That makes it the best final validation that the platform is complete enough for the rest of the dynamic-array roadmap.

## Test plan

Per `AGENTS.md`, engine behavior changes must be validated with headless tests in `src/engine/__tests__/`.

### A. Formula result model tests

File:

- [`src/engine/formula/__tests__/evaluator.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/__tests__/evaluator.test.ts:1)

Add tests for:

- multi-cell formula evaluation returning a non-scalar internal result
- reference-return behavior still preserving source row/column metadata
- computed arrays using `FormulaArrayValue` rather than pretending to be references

Current status:

- Coverage now includes non-scalar `INDEX` results, reference-result inspection, computed-array `TAKE` results, computed-array `SORT` / `SORTBY` / `UNIQUE` results, and downstream scalar consumers such as `SUM` / `ROWS` over shaped arrays.

### B. Spill engine tests

File:

- [`src/engine/__tests__/engine.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/__tests__/engine.test.ts:1)

Add tests for:

- anchor formula spilling into neighboring cells
- changing the formula and shrinking the spill footprint clears old derived cells
- editing a source cell recomputes the full spill footprint
- blocked spill target yields `#SPILL!` at the anchor and leaves blockers untouched
- merges blocking spill targets
- cross-sheet sources spilling at the anchor sheet

Current status:

- Coverage now includes `INDEX(...,0,...)` anchor spill, blocked spill, spill-footprint cleanup, spill-child dependency stabilization, and one anchor-spill case each for `TAKE`, `DROP`, `CHOOSECOLS`, `CHOOSEROWS`, `SORT`, `SORTBY`, and `UNIQUE`.

### C. Array-expression tests

File:

- [`src/engine/formula/__tests__/evaluator.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/__tests__/evaluator.test.ts:1)

Add tests for:

- `A1:A3>1`
- `A1:A3="x"`
- scalar-vs-array comparison lifting
- array-vs-array same-shape comparisons
- mismatched-shape comparison errors

### D. Per-function evaluator tests

File:

- [`src/engine/formula/__tests__/evaluator.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/__tests__/evaluator.test.ts:1)

Minimum cases:

- `TAKE`
  - positive row count
  - positive row/column count
  - negative count if supported
- `DROP`
  - positive row count
  - row/column count
  - negative count if supported
- `CHOOSECOLS`
  - single column
  - reordered columns
  - duplicate columns
  - out-of-bounds index
- `CHOOSEROWS`
  - single row
  - reordered rows
  - duplicate rows
  - out-of-bounds index
- `SORT`
  - default ascending
  - explicit descending
  - tie preservation / stable ordering if we choose that behavior
- `SORTBY`
  - one key
  - multiple keys if supported
- `UNIQUE`
  - row dedupe
  - stable output order
  - exactly-once option if supported
- `FILTER`
  - matching include mask
  - no matches
  - mask shape mismatch
  - multiple masks if supported

Current status:

- Coverage landed for `TAKE`, `DROP`, `CHOOSECOLS`, `CHOOSEROWS`, `SORT`, `SORTBY`, and `UNIQUE`, including computed-array inspection, downstream scalar consumers, negative counts, duplicate/reordered selectors, ordering defaults, multi-key sort behavior, dedupe semantics, and invalid-coordinate error cases.
- `FILTER` coverage remains to be added.

### E. End-to-end spill tests for the target functions

File:

- [`src/engine/__tests__/engine.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/__tests__/engine.test.ts:1)

Add at least one anchor-spill test for each of:

- `FILTER`
- `SORT`
- `SORTBY`
- `UNIQUE`

Also add one nested scalar-consumer case such as:

- `SUM(TAKE(FILTER(...), 3))`

This proves both:

- internal array consumption works
- final scalar reduction still works

Current status:

- Anchor-spill coverage is now in place for `TAKE`, `DROP`, `CHOOSECOLS`, `CHOOSEROWS`, `SORT`, `SORTBY`, and `UNIQUE`.
- Remaining spill target for this batch is `FILTER`.
- A nested scalar-consumer check already exists for the simple shaping slice via evaluator coverage such as `SUM(TAKE(...))`.

## Suggested PR slicing

### PR 1: spill platform

Status: complete.

- widen formula result typing
- add `FormulaArrayValue`
- add `#SPILL!`
- add spill ownership / projection in recalc
- teach cell/range reads to see spill children
- add initial engine tests

### PR 2: simple shape functions

Status: complete.

- `TAKE`
- `DROP`
- `CHOOSECOLS`
- `CHOOSEROWS`
- evaluator and engine spill coverage
- `#CALC!` support for empty `TAKE` / `DROP` results

### PR 3: order and dedupe functions

Status: complete.

- `SORT`
- `SORTBY`
- `UNIQUE`
- evaluator and engine spill coverage

### PR 4: array-lifted predicates and `FILTER`

Status: next, after the array-expression work in Phase 3.

- comparison lifting over arrays
- `FILTER`
- nested scalar-consumer coverage

## Recommended next coding step

Start with array-lifted comparisons, then land `FILTER` on top of the now-implemented shaping platform.

Concrete next implementation move:

1. Lift comparison operators over array-like values in the evaluator
2. Implement `FILTER`
3. Add evaluator coverage for include-mask behavior, empty results, and shape mismatch
4. Add engine-level anchor-spill coverage for `FILTER`
5. Add one nested scalar-consumer case such as `SUM(TAKE(FILTER(...), 3))`

Why this is the right next slice:

- the spill foundation plus the first shaping and computed-order functions are already in place
- the main missing ingredient is now array-lifted predicate evaluation rather than more array carriers
- `FILTER` is the remaining function in this batch that exercises both computed-array production and boolean-mask semantics together

## Notes

- This plan intentionally separates internal array semantics from visible grid spill behavior. We need both.
- `FILTER` is not the first function to implement even though it is a headline user-facing feature; it depends on more evaluator work than the other target functions.
- The first spill slice is intentionally conservative: it uses derived spill child cells plus a stabilization pass rather than a deeper spill-specific dependency graph.
- The shipped simple shape slice still has one parser-level caveat: blank middle arguments are not yet supported, so cols-only `TAKE` / `DROP` forms remain a follow-up.
- Once this platform exists, it also lowers the cost of the next dynamic-array batch listed in the gap report: `ARRAYFORMULA`, `SEQUENCE`, `TRANSPOSE`, `HSTACK`, `VSTACK`, `TOCOL`, `TOROW`, `WRAPROWS`, `WRAPCOLS`, `MAKEARRAY`, `BYROW`, `BYCOL`.
