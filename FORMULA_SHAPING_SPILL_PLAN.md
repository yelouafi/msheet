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
  - parser support now accepts omitted middle arguments for cols-only forms such as `TAKE(A1:C3,,2)` and `DROP(A1:C3,,2)`
- Completed computed-order slice:
  - implemented `SORT`, `SORTBY`, and `UNIQUE`
  - matched the intended Excel-style defaults for `SORT` row-vs-column orientation, `SORTBY` multi-key ordering, and `UNIQUE` `exactly_once`
  - kept ordering stable for ties by preserving original source order as the final tiebreaker
  - validated evaluator coverage plus anchor-spill engine coverage for ordering and dedupe semantics
- Completed predicate slice:
  - raw ranges now evaluate as reference results in expressions instead of defaulting to `#VALUE!`
  - lifted comparison operators over scalar/array and same-shape array/array operands
  - implemented `FILTER`
  - validated evaluator coverage for array expressions, `FILTER` include-mask behavior, `if_empty`, shape mismatch, and nested scalar consumers such as `SUM(TAKE(FILTER(...),2))`
  - validated anchor-spill engine coverage for `FILTER`
- Completed initial spill UI exposure slice:
  - spill-child selection/edit flows continue to resolve back to the anchor
  - the UI now outlines the full spill footprint when the active selection is a spill anchor
  - spill footprint highlighting now uses a contrasted secondary accent so it reads distinctly from the active selection outline
- Completed post-batch lookup spill follow-up:
  - `XLOOKUP` now returns matched row/column arrays instead of rejecting 2D return arrays
  - range-backed return arrays preserve reference slices so anchor spills stay tied to source coordinates
  - computed return arrays now slice and spill through the same dynamic-array result pipeline
- Started the next broader array slice:
  - implemented `SEQUENCE`
  - implemented `TRANSPOSE`
  - implemented `HSTACK`
  - implemented `VSTACK`
  - matched Excel-style defaults for `SEQUENCE` omitted `columns`, `start`, and `step`
  - matched Excel-style row/column axis swapping for `TRANSPOSE`
  - matched Excel-style horizontal append sizing and `#N/A` padding for `HSTACK`
  - matched Excel-style vertical append sizing and `#N/A` padding for `VSTACK`
  - parser support now accepts omitted-argument forms such as `SEQUENCE(,4,,2)`
  - validated evaluator coverage plus anchor-spill engine coverage for `SEQUENCE`, `TRANSPOSE`, `HSTACK`, and `VSTACK`
- Continued the broader array slice:
  - implemented `TOCOL`
  - implemented `TOROW`
  - matched Excel-style `ignore` modes for blanks and errors
  - matched Excel-style row-major default scanning plus `scan_by_column`
  - parser support now accepts omitted-middle-argument forms such as `TOCOL(A1:C3,,TRUE)` and `TOROW(A1:C3,,TRUE)`
  - validated evaluator coverage plus anchor-spill engine coverage for `TOCOL` and `TOROW`
- Continued the broader array slice again:
  - implemented `WRAPROWS`
  - implemented `WRAPCOLS`
  - matched Excel-style one-dimensional vector requirements
  - matched Excel-style `#NUM!` handling for `wrap_count < 1`
  - matched Excel-style default `#N/A` padding plus custom `pad_with` values
  - validated evaluator coverage plus anchor-spill engine coverage for `WRAPROWS` and `WRAPCOLS`
- Continued the broader array slice yet again:
  - implemented `MAKEARRAY`
  - implemented `BYROW`
  - implemented `BYCOL`
  - added minimal `LAMBDA` parser/evaluator groundwork for bound name references inside higher-order array helpers
  - matched Excel-style `MAKEARRAY` positive-dimension validation and lambda arity requirements
  - matched Excel-style `BYROW` / `BYCOL` lambda-parameter validation plus scalar-result requirements
  - validated evaluator coverage plus anchor-spill engine coverage for `MAKEARRAY`, `BYROW`, and `BYCOL`
- Completed the lambda-backed array slice:
  - implemented `MAP`
  - implemented `REDUCE`
  - implemented `SCAN`
  - matched Excel-style same-shape multi-array mapping for `MAP`
  - matched Excel-style scalar-result requirements for higher-order helper lambdas
  - matched Excel-style omitted-initial-value behavior for `REDUCE` and `SCAN`
  - parser support now accepts omitted-leading-argument forms such as `REDUCE(,A1:C3,LAMBDA(a,b,a+b))` and `SCAN(,A1:C3,LAMBDA(a,b,a+b))`
  - validated evaluator coverage for `MAP`, `REDUCE`, and `SCAN`, plus anchor-spill engine coverage for `MAP` and `SCAN`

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

## Remaining follow-ups

### 1. Array-aware expression evaluation and the first broader lifting milestone are now in place

- Raw ranges can now participate in expressions as reference results.
- Comparison lifting still works for scalar-vs-array and same-shape array-vs-array cases, which is enough for Excel-style `FILTER` predicates such as `B2:B10="x"`.
- The shared lifting/coercion groundwork is now consumed by a broader first milestone too:
  - [`src/engine/formula/array-lifting.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/array-lifting.ts:1) provides opt-in lifting helpers for unary, binary, ternary, and quaternary mappings
  - [`src/engine/formula/coercion.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/coercion.ts:1) separates `CellValue` coercion from `FormulaResult` scalarization
  - [`src/engine/formula/evaluator.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/evaluator.ts:1) now lifts the binary operators `+`, `-`, `*`, `/`, `^`, and `&`
  - lifted function families now include:
    - text: `SEARCH`, `FIND`, `LEN`, `LOWER`, `UPPER`, `TRIM`, `CLEAN`, `EXACT`, `LEFT`, `RIGHT`, `MID`, `SUBSTITUTE`, `REPLACE`, `PROPER`, `REPT`
    - information: `ISNUMBER`, `ISTEXT`, `ISERROR`, `ISERR`, `ISNA`, `ISBLANK`
    - unary math/date/conversion: `ABS`, `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `INT`, `TRUNC`, `YEAR`, `MONTH`, `DAY`, `VALUE`, `DATEVALUE`, `TIMEVALUE`
- That means the current dynamic-array surface now supports both explicit shaping and the first meaningful layer of Excel-style scalar-function composition over arrays.
- Remaining follow-up is narrower:
  - some logical helpers still consume arrays scalar-only, especially `IFS`, `AND`, `OR`, `XOR`, and `SWITCH`
  - a smaller tail of text helpers such as `ARABIC`, `CHAR`, `CODE`, `CONCATENATE` / `CONCAT`, `ROMAN`, and `T` still follows scalar-only paths
  - advanced non-scalar broadcasting remains intentionally out of scope
- Representative current behavior:
  - `FILTER(B1:C3,ISNUMBER(SEARCH(A5,A1:A3)),"No Match")` now works
  - `ABS(B1:B3)`, `YEAR(C1:C3)`, and `A1:A3+1` now spill element-wise results
  - `LEFT(A1:A3,B1:B3)` now spills and preserves per-cell validation errors
  - `IF(A1:A3>0,B1:B3,C1:C3)` now spills and ignores unselected branch errors
  - shape mismatches such as `ROUND(A1:A3,B1:B2)` still return `#VALUE!`
- The remaining work is now mostly follow-up function-family migration and selective logical lifting, not missing core infrastructure or operator lifting.

Relevant code:

- [`src/engine/formula/array-lifting.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/array-lifting.ts:1)
- [`src/engine/formula/evaluator.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/evaluator.ts:1)
- [`src/engine/formula/coercion.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/coercion.ts:1)
- [`src/engine/formula/reference-value.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/reference-value.ts:1)
- lifted function-family call sites in [`src/engine/formula/function-groups/text.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/text.ts:1), [`src/engine/formula/function-groups/information.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/information.ts:1), [`src/engine/formula/function-groups/math.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/math.ts:1), [`src/engine/formula/function-groups/date.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/date.ts:1), and [`src/engine/formula/function-groups/conversion.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/conversion.ts:1)

### 2. Predicate-based shaping for this batch is complete

- The engine now has `FormulaArrayValue` and spill projection support.
- `FILTER` now runs on top of that platform too.
- The current behavior follows the pinned Excel-style v1 surface: one include mask plus optional `if_empty`, with row-wise or column-wise masks that must align to the source shape.
- The adjacent parser follow-up for omitted-argument `TAKE` / `DROP` forms is now closed.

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
- Initial spill UI exposure is now in place:
  - spill-child selection/edit flows resolve to the anchor
  - the formula bar continues to show the anchor formula
  - the grid overlays the full spill footprint with a secondary outline distinct from the active selection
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
- [`src/ui/FormulaBar.tsx`](/Users/yelouafi/cod/demos/msheet/src/ui/FormulaBar.tsx:1)
- [`src/ui/FillHandleOverlay.tsx`](/Users/yelouafi/cod/demos/msheet/src/ui/FillHandleOverlay.tsx:1)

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

Status: complete.

Delivered:

- raw range expressions now evaluate to reference results instead of `#VALUE!`
- comparison operators lift over scalar/reference/computed-array values
- same-shape array comparisons return computed boolean arrays; mismatched shapes yield `#VALUE!`
- evaluator coverage now includes raw range results, scalar-vs-array comparisons, same-shape array comparisons, and mismatch errors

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

Parser follow-up now complete:

- cols-only omitted-argument forms such as `TAKE(A1:C3,,2)` and `DROP(A1:C3,,2)` now parse and evaluate through the same shaping/spill path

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

Status: complete.

`FILTER` should be last because it depends on both:

- computed array output
- array-aware predicate evaluation

That makes it the best final validation that the platform is complete enough for the rest of the dynamic-array roadmap.

Delivered:

- implemented `FILTER`
- shipped the pinned Excel-style v1 surface: one include mask plus optional `if_empty`
- support row-wise or column-wise masks that align to the source height/width
- return `#CALC!` for empty results when `if_empty` is omitted
- added evaluator coverage for matches, empty results, `if_empty`, shape mismatch, and nested scalar consumers
- added engine-level anchor-spill coverage for `FILTER`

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

- Coverage now includes non-scalar `INDEX` results, reference-result inspection, computed-array `TAKE` results, computed-array `SORT` / `SORTBY` / `UNIQUE` / `FILTER` / `MAP` / `SCAN` results, and downstream scalar consumers such as `SUM` / `ROWS` over shaped arrays.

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

- Coverage now includes `INDEX(...,0,...)` anchor spill, blocked spill, spill-footprint cleanup, spill-child dependency stabilization, and one anchor-spill case each for `TAKE`, `DROP`, `CHOOSECOLS`, `CHOOSEROWS`, `SORT`, `SORTBY`, `UNIQUE`, `MAP`, and `SCAN`.

### C. Array-expression tests

File:

- [`src/engine/formula/__tests__/evaluator.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/__tests__/evaluator.test.ts:1)

Add tests for:

- `A1:A3>1`
- `A1:A3="x"`
- scalar-vs-array comparison lifting
- array-vs-array same-shape comparisons
- mismatched-shape comparison errors

Current status:

- Coverage now includes raw range expressions, scalar-vs-array comparisons, same-shape array comparisons, and mismatched-shape comparison errors.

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

- Coverage landed for `TAKE`, `DROP`, `CHOOSECOLS`, `CHOOSEROWS`, `SORT`, `SORTBY`, `UNIQUE`, `FILTER`, `MAP`, `REDUCE`, and `SCAN`, including computed-array inspection, downstream scalar consumers, negative counts, duplicate/reordered selectors, ordering defaults, multi-key sort behavior, dedupe semantics, include-mask behavior, `if_empty`, omitted initial values, and invalid-coordinate or shape-mismatch cases.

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

- Anchor-spill coverage is now in place for `TAKE`, `DROP`, `CHOOSECOLS`, `CHOOSEROWS`, `SORT`, `SORTBY`, `UNIQUE`, `FILTER`, `MAP`, and `SCAN`.
- Nested scalar-consumer coverage now explicitly includes `FILTER` via evaluator checks such as `SUM(TAKE(FILTER(...),2))`.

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

Status: complete.

- comparison lifting over arrays
- `FILTER`
- nested scalar-consumer coverage

### PR 5: lambda-backed higher-order array helpers

Status: complete.

- `MAP`
- `REDUCE`
- `SCAN`
- parser coverage for omitted-leading-argument `REDUCE` / `SCAN` forms
- evaluator coverage plus engine spill coverage where the result shape is non-scalar

## Recommended next coding step

Start the next post-lambda spill follow-up rather than more work inside this now-complete higher-order array slice.

Concrete next implementation move:

1. Revisit the conservative spill-dependency stabilization pass if broader array adoption exposes recalculation edge cases
2. Decide whether the next parity cleanup should prioritize the hidden-row/nested semantics in `SUBTOTAL` / `AGGREGATE` or the remaining dynamic-array backlog such as `ARRAYFORMULA`, `EXPAND`, `RANDARRAY`, `MMULT`, and `SUMPRODUCT`
3. Run a broader UI validation pass for spill-heavy formulas across selection, clipboard, formatting, and merged-cell flows

Why this is the right next slice:

- the target function set for this plan is now complete
- the engine and UI now both expose the current spill platform end to end, including higher-order array helpers
- the next highest-value gap has moved from lambda-batch delivery to deeper spill-dependency follow-up, remaining array helpers, and parity cleanup around aggregate semantics

## Notes

- This plan intentionally separates internal array semantics from visible grid spill behavior. We need both.
- `FILTER` was intentionally last in this batch because it depended on the comparison-lifting work; that dependency is now satisfied and the function is shipped.
- The first spill slice is intentionally conservative: it uses derived spill child cells plus a stabilization pass rather than a deeper spill-specific dependency graph.
- The UI now has an initial Excel-style spill exposure layer too: the formula bar stays anchored to the spill owner, and the spill footprint is rendered with a contrasted secondary outline.
- The shipped array batch no longer has the omitted-argument caveat: cols-only `TAKE` / `DROP` forms plus omitted-initial-value `REDUCE` / `SCAN` forms now parse and run through the existing evaluator and spill platform.
- Once this platform exists, it also lowers the cost of the remaining dynamic-array backlog listed in the gap report: `ARRAYFORMULA`, `ARRAYTOTEXT`, `ARRAY_CONSTRAIN`, `EXPAND`, `FLATTEN`, `RANDARRAY`, `MMULT`, `SUMPRODUCT`, and related matrix-oriented helpers.
