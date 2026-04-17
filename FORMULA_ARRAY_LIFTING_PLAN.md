# Formula Array-Lifting Plan

Generated: 2026-04-17

## Scope

- Goal: turn the cross-cutting array-lifting gap identified in [`FORMULA_GAP_REPORT.md`](/Users/yelouafi/cod/demos/msheet/FORMULA_GAP_REPORT.md:1) and [`FORMULA_SHAPING_SPILL_PLAN.md`](/Users/yelouafi/cod/demos/msheet/FORMULA_SHAPING_SPILL_PLAN.md:1) into a dedicated engine-first implementation plan.
- Semantics target for this batch: Excel-style dynamic-array composition.
- Immediate user-facing unlock: formulas such as `FILTER(DataRange, ISNUMBER(SEARCH(SearchCell, ColumnToSearch)), "No Match")` should work end to end.
- Primary problem statement: the engine already supports dynamic-array shaping and spill, but most ordinary scalar functions still collapse array inputs to the top-left cell or reject non-`1x1` arrays with `#VALUE!`.

## Status

- Completed groundwork slice:
  - added opt-in lifting infrastructure in `src/engine/formula/array-lifting.ts`
  - implemented shared shape resolution, scalar/array element extraction, computed-array construction, and `liftUnary` / `liftBinary` / `liftTernary`
  - migrated comparison evaluation to the shared lifting helper so array comparison behavior now runs through the same v1 lifting platform intended for later function batches
  - added focused helper coverage in `src/engine/formula/__tests__/array-lifting.test.ts`
  - added engine spill coverage proving a lifted comparison formula spills and preserves per-cell errors
- Completed coercion split slice:
  - added explicit cell-level coercion helpers in `src/engine/formula/coercion.ts`: `coerceScalarToNumeric`, `coerceScalarToText`, and `isTruthyCellValue`
  - preserved existing `coerceToNumeric`, `coerceToText`, and `isTruthyValue` semantics for scalar consumers by keeping `FormulaResult` scalarization there
  - switched existing element-wise consumers in the evaluator and selected aggregate / lookup / math helpers over to the new cell-level helpers
  - added focused coercion coverage in `src/engine/formula/__tests__/coercion.test.ts`
- Current next slice:
  - Phase 3 predicate-unlock function migration for text and information helpers

## Current gap

- The current engine is already array-aware in a few important places:
  - comparison operators in expressions such as `A1:A5="x"`
  - explicit shaping functions such as `FILTER`, `SORT`, `TAKE`, `UNIQUE`, `MAP`, and `SCAN`
  - selected scalar consumers that intentionally read array-like results
- The missing parity gap is broader than `SEARCH`:
  - text coercion often scalarizes array-like values to the top-left cell
  - numeric coercion often rejects array-like values unless they are `1x1`
  - information predicates usually stay scalar instead of producing element-wise boolean masks
  - arithmetic and concatenation operators are only partially array-aware today
- Representative current evaluator behavior:
  - `LEN(A1:A3) => 3`
  - `UPPER(A1:A3) => "FOO"`
  - `SEARCH(A5,A1:A3) => #VALUE!`
  - `ISNUMBER(B1:B3) => FALSE`
  - `ABS(B1:B3) => #VALUE!`
  - `YEAR(C1:C3) => #VALUE!`
  - `A1:A3&"!" => "foo!"`
  - `A1:A3+1 => #VALUE!`
  - `FILTER(B1:C3,ISNUMBER(SEARCH(A5,A1:A3)),"No Match") => #VALUE!`

## Goals

- Make supported scalar functions compose with range/computed-array operands in the same formulas where Excel users expect dynamic-array lifting.
- Preserve the existing shaping/spill platform rather than replacing it.
- Deliver the first batch in a way that unlocks predicate-heavy formulas before broadening into lower-priority function families.
- Keep semantics explicit and test-driven so we do not accidentally regress functions that should remain reducers, reference-returners, or shape-aware special cases.

## Non-goals

- Do not add blanket automatic lifting for every function in the registry.
- Do not change aggregate/reducer semantics such as `SUM`, `COUNTIF`, `AND`, `OR`, `SUBTOTAL`, or `AGGREGATE` as part of this first batch.
- Do not attempt full Excel parity for every array-broadcasting corner case in one pass.
- Do not rewrite the spill platform or dependency model as part of this work.

## Key decisions to pin early

### 1. Opt-in lifting, not blanket lifting

- We should not make `evaluate(functionCall)` auto-lift every function call.
- Too many existing functions have special semantics:
  - reducers aggregate over whole ranges
  - lookup/reference functions return references or shaped arrays
  - shape functions already manage their own array contracts
- Recommendation: add explicit lifting helpers and migrate functions in batches.

### 2. Preserve current scalar coercion helpers for scalar consumers

- We should not silently change `coerceToText(...)` or `coerceToNumeric(...)` to globally map arrays.
- Too much current code relies on those helpers meaning "coerce this formula result to one scalar value".
- Recommendation: keep current scalar coercion helpers intact and add separate lifting-aware helpers for new call sites.

### 3. Start with simple broadcasting rules

- For v1, support:
  - scalar vs array
  - array vs scalar
  - same-shape array vs array
- For v1, reject:
  - mismatched non-scalar shapes
  - more advanced row-vector/column-vector broadcasting
- Recommendation: mismatched non-scalar shapes should yield `#VALUE!`, matching the current comparison-lifting pattern.

### 4. Lifted outputs should be computed arrays

- Element-wise scalar-function results should come back as `FormulaArrayValue`.
- We should not try to pretend those results are source-backed references.
- That matches the existing shaping/higher-order platform and keeps spill behavior consistent.

## Microsoft-source spec notes

The following points are grounded in Microsoft’s own Support and Learn docs and should tighten the v1 spec.

### 1. Array evaluation and lifting are real Excel concepts, not just community shorthand

- Microsoft Learn distinguishes:
  - implicit intersection evaluation (`IIE`)
  - array evaluation (`AE`)
- Microsoft explicitly says that when a multi-cell range is passed to a function expecting a single value:
  - `IIE` chooses the intersecting cell
  - `AE` calls the function with each cell and returns an array of results
- Microsoft also explicitly names that `AE` behavior "lifting".
- Since dynamic-array Excel made `AE` the default, lifted behavior is part of modern Excel’s formula semantics, not an edge case.

Primary source:

- [Formula vs Formula2](https://learn.microsoft.com/en-us/office/vba/excel/concepts/cells-and-ranges/range-formula-vs-formula2)

### 2. The old scalarization rules are exactly the behavior that `@` forces

- Microsoft Support says implicit intersection reduces many values to one:
  - a single item stays as-is
  - a range resolves to the intersecting row/column cell
  - an array resolves to the top-left value
- This matches the behavior our engine currently applies too broadly today.
- In modern Excel, that scalarization should happen only when implicit intersection is requested, not as the default for dynamic-array formulas.

Primary source:

- [Implicit intersection operator: @](https://support.microsoft.com/en-us/office/implicit-intersection-operator-ce3be07b-0101-4450-a24e-c1c999be2b34)

### 3. Ordinary scalar functions do lift over arrays in Excel

- Microsoft Learn gives an explicit example where `SQRT(A1:A4)` is treated as a function expecting a single value but given a multi-cell range.
- Microsoft Support’s array-formula guide also shows ordinary scalar functions operating over arrays:
  - `LEN(C9:C13)` returns the length of each text item in the range
  - `ISERROR(Data)` produces an element-wise error mask
  - `TEXT(DATE(YEAR(TODAY()),SEQUENCE(1,12),1),"mmm")` uses `TEXT`, `DATE`, and `YEAR` in an array-producing composition
- Microsoft Support also documents that `IFERROR` returns an array of per-cell results when its `value` argument is an array formula.

Spec implication:

- We should treat lifted behavior for ordinary scalar text/info/date/math functions as Excel-aligned, not as a dynamic-array extension we invented.

Primary sources:

- [Formula vs Formula2](https://learn.microsoft.com/en-us/office/vba/excel/concepts/cells-and-ranges/range-formula-vs-formula2)
- [Guidelines and examples of array formulas](https://support.microsoft.com/en-gb/office/guidelines-and-examples-of-array-formulas-7d94a64e-3ff3-4686-9372-ecfd5caa57c7)
- [SEQUENCE function](https://support.microsoft.com/en-gb/office/sequence-function-57467a98-57e0-4817-9f14-2eb78519ca90)
- [IFERROR function](https://support.microsoft.com/en-us/office/iferror-function-c526fd07-caeb-47b8-8bb6-63f3e417f611)

### 4. SEARCH/FIND themselves are still standard scalar-text functions

- Microsoft’s `SEARCH` and `FIND` docs still describe their normal scalar signatures:
  - `SEARCH(find_text, within_text, [start_num])`
  - `FIND(find_text, within_text, [start_num])`
- `SEARCH` is case-insensitive and supports wildcards.
- `FIND` is case-sensitive and does not support wildcards.
- Both return `#VALUE!` when the search text is not found.

Spec implication:

- We should keep the normal scalar semantics per element while making the function lift over array-valued arguments under AE.
- The third argument remains a start position, not a fallback value.

Primary sources:

- [SEARCH function](https://support.microsoft.com/en-us/office/search-function-9ab04538-0e55-4719-a72e-b6f54513b495)
- [FIND function](https://support.microsoft.com/en-us/office/find-function-c7912941-af2a-4bdf-a553-d0d89b0a0628)

### 5. FILTER’s contract is explicit and should stay tight

- Microsoft says `FILTER` uses a Boolean include array whose height or width matches the source array.
- If any include value is an error or cannot be converted to Boolean, `FILTER` returns an error.
- If the filtered result is empty and `[if_empty]` is omitted, Excel returns `#CALC!` because Excel does not currently support empty arrays.
- Microsoft’s own examples use arithmetic composition for multiple criteria:
  - `*` for AND
  - `+` for OR

Spec implication:

- Our lifted predicate work should continue to target boolean-mask production that feeds directly into `FILTER`.
- We should preserve the existing `FILTER` shape/error contract rather than loosening it.

Primary source:

- [FILTER function](https://support.microsoft.com/en-au/office/filter-function-f4f7cb66-82eb-4767-8f7c-4877ad80c759)

### 6. Non-array-branded functions can still return dynamic arrays when given array arguments

- Microsoft Support explicitly documents `=VLOOKUP(A2:A7,A:C,2,FALSE)` as a dynamic-array formula that spills.
- That is strong evidence that modern Excel does not reserve lifting/spilling only for functions marketed as dynamic-array functions.

Spec implication:

- It is Excel-aligned for us to let existing scalar-returning functions produce computed arrays when array-valued inputs are supplied.

Primary source:

- [#SPILL! error - Extends beyond the worksheet's edge](https://support.microsoft.com/en-us/office/-spill-error-extends-beyond-the-worksheet-s-edge-b3406d00-be0b-4a68-9976-40143ec7b55f)

### 7. Same-shape requirements are documented more clearly than generic broadcasting

- Microsoft’s array-formula guidance repeatedly documents same-size / same-dimension requirements when comparing two ranges element-wise.
- I did not find an official Microsoft source that clearly documents generic row-vector/column-vector broadcasting rules for ordinary lifted scalar functions and operators.

Spec implication:

- For v1, stay conservative:
  - support scalar vs array
  - support array vs scalar
  - support same-shape array vs array
  - reject broader non-scalar shape mismatches with `#VALUE!`
- If we later want row-vector/column-vector broadcasting, verify it separately against stronger primary sources or real Excel behavior.

Primary sources:

- [Guidelines and examples of array formulas](https://support.microsoft.com/en-gb/office/guidelines-and-examples-of-array-formulas-7d94a64e-3ff3-4686-9372-ecfd5caa57c7)
- [Formula vs Formula2](https://learn.microsoft.com/en-us/office/vba/excel/concepts/cells-and-ranges/range-formula-vs-formula2)

## Proposed architecture

### Phase 0: semantic inventory and locking tests

Status: not started.

Before writing infrastructure, pin expected behavior for a narrow but representative set of formulas:

- predicate-oriented composition:
  - `ISNUMBER(SEARCH(E1,A1:A5))`
  - `FILTER(B1:C5,ISNUMBER(SEARCH(E1,A1:A5)),"No Match")`
  - `FILTER(B1:B5,ISTEXT(LOWER(A1:A5)),"No Match")`
- unary element-wise text/info/math/date cases:
  - `LEN(A1:A3)`
  - `UPPER(A1:A3)`
  - `ABS(B1:B3)`
  - `YEAR(C1:C3)`
- operator composition:
  - `A1:A3&"!"`
  - `A1:A3+1`
  - `A1:A3+B1:B3`
- mismatch cases:
  - `SEARCH(A1:A2,B1:B3)`
  - `ABS(A1:B2+C1:C3)`

Why this phase matters:

- It forces us to pin the intended lifting/broadcasting rules before code changes spread across many functions.
- It gives us a failure corpus that protects against partial implementations that only fix one showcase formula.

### Phase 1: add generic array-lifting helpers

Status: complete.

Build reusable helpers for element-wise mapping instead of patching each function ad hoc.

Suggested additions:

- a new helper module such as `src/engine/formula/array-lifting.ts`
- helpers along these lines:
  - `liftUnary`
  - `liftBinary`
  - `liftTernary`
  - shape-resolution helper for scalar/array/same-shape-array arguments
  - element extraction helper that returns the current cell from a scalar or array-like input
  - computed-array construction helper returning `FormulaArrayValue`

Desired behavior:

- preserve scalar outputs when all inputs are scalar
- return `FormulaArrayValue` when any opted-in lifted operand is array-like
- propagate element errors cell-by-cell
- reject mismatched non-scalar shapes with `#VALUE!`

Important guardrail:

- keep this layer opt-in; do not route all function calls through it by default

Implemented in the current codebase:

- [`src/engine/formula/array-lifting.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/array-lifting.ts:1) now provides `resolveArrayLiftShape`, `getLiftedElement`, `createLiftedArrayValue`, `liftUnary`, `liftBinary`, and `liftTernary`
- [`src/engine/formula/evaluator.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/evaluator.ts:152) comparison evaluation now uses `liftBinary(...)` instead of bespoke comparison-only lifting logic
- focused infrastructure coverage now lives in [`src/engine/formula/__tests__/array-lifting.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/__tests__/array-lifting.test.ts:1) plus an engine spill regression in [`src/engine/__tests__/engine.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/__tests__/engine.test.ts:1219)

### Phase 2: separate scalar coercion from element coercion

Status: complete.

Current root issue:

- `coerceToText(...)` and `coerceToNumeric(...)` both currently interpret array-like inputs as a scalar operation
- that is correct for many existing scalar consumers, but wrong for lifted function families

Recommended direction:

- keep existing scalar helpers as-is for reducers and scalar-only code paths
- add explicit per-element coercion helpers that accept a single cell value instead of a full `FormulaResult`
- use those new element coercion helpers inside the array-lifting layer and lifted function wrappers

Relevant code:

- [`src/engine/formula/coercion.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/coercion.ts:1)
- [`src/engine/formula/reference-value.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/reference-value.ts:1)

Implemented in the current codebase:

- [`src/engine/formula/coercion.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/coercion.ts:1) now separates `CellValue` coercion from `FormulaResult` coercion via `coerceScalarToNumeric`, `coerceScalarToText`, and `isTruthyCellValue`
- the existing `FormulaResult` helpers still intentionally scalarize arrays for reducer/scalar-only code paths, so this phase did not change global coercion semantics
- selected existing element-wise consumers now call the scalar helpers directly, including comparison fallback logic in [`src/engine/formula/evaluator.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/evaluator.ts:167), number collection in [`src/engine/formula/function-groups/shared.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/shared.ts:8), aggregate criteria/result handling in [`src/engine/formula/function-groups/aggregates.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/aggregates.ts:323), `FILTER` mask truthiness in [`src/engine/formula/function-groups/lookup.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/lookup.ts:816), and range coefficient collection in [`src/engine/formula/function-groups/math.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/math.ts:266)
- focused coercion coverage now lives in [`src/engine/formula/__tests__/coercion.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/__tests__/coercion.test.ts:1)

### Phase 3: predicate-unlock function batch

Status: not started.

This should be the first implementation batch because it unlocks the most important real formulas with the smallest semantic surface.

Recommended initial functions:

- text:
  - `SEARCH`
  - `FIND`
  - `LEN`
  - `LOWER`
  - `UPPER`
  - `TRIM`
  - `CLEAN`
  - `EXACT`
- information:
  - `ISNUMBER`
  - `ISTEXT`
  - `ISERROR`
  - `ISERR`
  - `ISNA`
  - `ISBLANK`

Why this batch first:

- it unlocks `FILTER(..., ISNUMBER(SEARCH(...)), ...)`
- it validates both text-producing and boolean-mask-producing element-wise paths
- it avoids immediately mixing in broader numeric/date semantics

Implementation preference:

- add focused wrappers inside the text and information function-group modules
- do not try to retrofit all groups at once

### Phase 4: operator and unary numeric/date batch

Status: not started.

Once predicate-style lifting is stable, extend the same infrastructure to:

- evaluator operators:
  - `+`
  - `-`
  - `*`
  - `/`
  - `^`
  - `&`
- unary numeric/date/conversion helpers with straightforward scalar semantics:
  - `ABS`
  - `ROUND`
  - `ROUNDUP`
  - `ROUNDDOWN`
  - `INT`
  - `TRUNC`
  - `YEAR`
  - `MONTH`
  - `DAY`
  - `VALUE`
  - `DATEVALUE`
  - `TIMEVALUE`

Why this is a separate phase:

- operator lifting touches the evaluator, not just function-group call sites
- numeric/date coercion semantics are more likely to expose edge cases than predicate-oriented text/info lifting

### Phase 5: broader parity follow-up

Status: not started.

After the first two batches land, decide whether to continue with:

- more text functions:
  - `LEFT`
  - `RIGHT`
  - `MID`
  - `SUBSTITUTE`
  - `REPLACE`
  - `PROPER`
  - `REPT`
- more math/date functions
- selective logical lifting for functions such as `IF`
- more advanced broadcasting if real formulas justify it

This phase should be driven by actual remaining parity gaps, not by a blanket "make everything lift" policy.

## Suggested code touch points

- core evaluator/coercion:
  - [`src/engine/formula/evaluator.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/evaluator.ts:1)
  - [`src/engine/formula/coercion.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/coercion.ts:1)
  - [`src/engine/formula/reference-value.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/reference-value.ts:1)
- shared helper module now in place:
  - [`src/engine/formula/array-lifting.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/array-lifting.ts:1)
- first function families to migrate:
  - [`src/engine/formula/function-groups/text.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/text.ts:1)
  - [`src/engine/formula/function-groups/information.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/information.ts:1)
- later batches:
  - [`src/engine/formula/function-groups/math.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/math.ts:1)
  - [`src/engine/formula/function-groups/date.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/date.ts:1)

## Testing plan

Any engine behavior change here must be validated with headless tests in `src/engine/__tests__/` per repo guidance, plus focused evaluator coverage in `src/engine/formula/__tests__/`.

Already completed as infrastructure coverage:

- [`src/engine/formula/__tests__/array-lifting.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/__tests__/array-lifting.test.ts:1) now covers scalar preservation, scalar/array broadcasting, same-shape validation, computed-array construction, default per-cell error propagation, and ternary opt-out behavior
- [`src/engine/formula/__tests__/coercion.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/__tests__/coercion.test.ts:1) now covers the split between `CellValue` coercion and `FormulaResult` scalarization
- [`src/engine/__tests__/engine.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/__tests__/engine.test.ts:1219) now verifies that a lifted comparison expression spills and preserves an error cell inside the spill footprint

### A. Evaluator tests

Add focused coverage in [`src/engine/formula/__tests__/evaluator.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/__tests__/evaluator.test.ts:1) for:

- unary lifted functions over ranges
- scalar-vs-array and same-shape array-vs-array function calls
- mismatch errors
- nested formulas combining lifted scalar functions with shaping functions
- operator lifting over arrays
- downstream scalar consumers over newly lifted arrays

Minimum must-have formulas:

- `SEARCH(E1,A1:A5)`
- `ISNUMBER(SEARCH(E1,A1:A5))`
- `FILTER(B1:C5,ISNUMBER(SEARCH(E1,A1:A5)),"No Match")`
- `LEN(A1:A3)`
- `UPPER(A1:A3)`
- `ABS(B1:B3)`
- `YEAR(C1:C3)`
- `A1:A3&"!"`
- `A1:A3+1`

### B. Engine spill tests

Add end-to-end coverage in [`src/engine/__tests__/engine.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/__tests__/engine.test.ts:1) for:

- a formula anchor spilling the result of a lifted scalar-function composition
- source edits changing the spilled result
- no-match fallback behavior through `FILTER(...,"No Match")`
- spill resize behavior if the include mask changes

Minimum must-have anchor case:

- `=FILTER(B1:C5,ISNUMBER(SEARCH(E1,A1:A5)),"No Match")`

### C. Regression coverage

Add explicit checks that existing scalar-only and reducer semantics do not change accidentally:

- `SUM(A1:A3)` still behaves as a reducer, not an element-wise spill
- `ROWS(FILTER(...))` still consumes array results correctly
- `XLOOKUP`, `INDEX`, `MAP`, `REDUCE`, and `SCAN` still preserve their existing array contracts

## Recommended PR slicing

### PR 1: semantic tests plus lifting helpers

Status: complete.

- landed the reusable array-lifting helper layer
- landed element-coercion helpers without changing global scalar coercion semantics
- migrated the comparison path and a small set of existing element-wise consumers to the new infrastructure
- added focused helper/coercion tests plus an engine spill regression for lifted comparison behavior

### PR 2: predicate-unlock batch

Status: next.

- migrate `SEARCH`, `FIND`, and the selected text/info predicates
- land the `FILTER(..., ISNUMBER(SEARCH(...)), ...)` end-to-end scenario
- validate spill behavior through engine tests

### PR 3: operator and numeric/date batch

- lift `&` and arithmetic operators
- lift the first unary numeric/date/conversion helpers
- add mismatch/error coverage

### PR 4: follow-up parity batch

- expand to the next set of text/math/date/logical functions only after the first three PRs stabilize

## Exit criteria for the first milestone

The first milestone is done when all of the following are true:

- `SEARCH`, `ISNUMBER`, and `FILTER` compose the way Excel users expect for a column predicate
- text/info lifting over ranges returns computed arrays instead of top-left scalarization
- scalar-vs-array and same-shape array-vs-array function calls work for the initial batch
- mismatched non-scalar shapes yield `#VALUE!`
- engine spill behavior is covered end to end for at least one lifted composition formula
- reducers and existing shaping/reference-return functions do not regress

## Recommended next coding step

Start with Phase 3 on top of the already-landed lifting/coercion infrastructure, but keep the implementation target scoped to the predicate-unlock batch.

Concrete next move:

1. Add failing evaluator and engine tests for `SEARCH`, `ISNUMBER`, and `FILTER` composition.
2. Wrap only the first text/info functions needed to make those tests pass using the existing lifting helpers.
3. Keep operators and numeric/date families out of scope until the predicate path is stable.

Why this is the right next slice:

- it attacks the highest-value real-world formula gap
- it exercises the architecture we already landed before touching math/date/operator semantics
- it keeps the first delivery small enough to review safely

## Notes

- The main design trap here is changing scalar coercion globally; that would create hard-to-predict regressions in existing reducers and scalar functions.
- The safest path is explicit, opt-in lifting per function family.
- The long-term payoff is bigger than one feature: this phase improves parity for many already-implemented functions and makes the current dynamic-array platform feel coherent instead of special-cased.
