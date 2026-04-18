# Formula Array-Lifting Plan

Generated: 2026-04-17

## Scope

- Goal: turn the cross-cutting array-lifting gap identified in [`FORMULA_GAP_REPORT.md`](/Users/yelouafi/cod/demos/msheet/FORMULA_GAP_REPORT.md:1) and [`FORMULA_SHAPING_SPILL_PLAN.md`](/Users/yelouafi/cod/demos/msheet/FORMULA_SHAPING_SPILL_PLAN.md:1) into a dedicated engine-first implementation plan.
- Semantics target for this batch: Excel-style dynamic-array composition.
- Immediate user-facing unlock: formulas such as `FILTER(DataRange, ISNUMBER(SEARCH(SearchCell, ColumnToSearch)), "No Match")` should work end to end.
- Primary problem statement: the engine already supports dynamic-array shaping and spill, but many ordinary scalar functions still collapse array inputs to the top-left cell or reject non-`1x1` arrays with `#VALUE!`.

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
- Completed Phase 3 predicate-unlock batch:
  - migrated `SEARCH`, `FIND`, `LEN`, `LOWER`, `UPPER`, `TRIM`, `CLEAN`, and `EXACT` in `src/engine/formula/function-groups/text.ts`
  - migrated `ISNUMBER`, `ISTEXT`, `ISERROR`, `ISERR`, `ISNA`, and `ISBLANK` in `src/engine/formula/function-groups/information.ts`
  - landed evaluator coverage plus engine spill coverage for `FILTER(..., ISNUMBER(SEARCH(...)), "No Match")`, including spill resize and fallback behavior
- Completed Phase 4 operator and unary numeric/date/conversion batch:
  - migrated evaluator operators `+`, `-`, `*`, `/`, `^`, and `&` to the shared lifting path
  - migrated `ABS`, `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `INT`, `TRUNC`, `YEAR`, `MONTH`, `DAY`, `VALUE`, `DATEVALUE`, and `TIMEVALUE`
  - landed evaluator and engine coverage for per-cell division errors, arithmetic-mask `FILTER` formulas, `ROUND` with digit arrays, `YEAR` spill recalculation, and per-cell conversion parse errors
- Completed Phase 5 text follow-up batch:
  - migrated `LEFT`, `RIGHT`, `MID`, `SUBSTITUTE`, `REPLACE`, `PROPER`, and `REPT` in `src/engine/formula/function-groups/text.ts`
  - extended `src/engine/formula/array-lifting.ts` with `liftQuaternary(...)` so the 4-argument text helpers can stay on the shared lifting path
  - landed evaluator coverage for remaining text helper lifting, mismatch handling, and per-cell validation errors, plus engine spill coverage for `LEFT(A1:A3,B1:B3)` recalculation
- Completed Phase 5 logical follow-up batch:
  - migrated `IF`, `IFERROR`, `IFNA`, and `NOT` in `src/engine/formula/function-groups/logical.ts`
  - preserved scalar `IF` laziness while adding array-aware per-cell branch selection for array conditions
  - landed evaluator coverage for lifted logical branching, per-cell error replacement, `NOT` masks, and mismatch handling, plus engine spill coverage for `IF(A1:A3>0,B1:B3,C1:C3)` recalculation
- Completed Phase 5 logical branching follow-up batch:
  - migrated `IFS` and `SWITCH` in `src/engine/formula/function-groups/logical.ts`
  - preserved scalar laziness for scalar-only calls while adding array-aware per-cell branch and case selection when conditions or cases are array-like
  - kept reducer-style logical helpers `AND`, `OR`, and `XOR` conservative and non-spilling in this batch
  - landed evaluator coverage for lifted `IFS` / `SWITCH`, mismatch handling, and reducer non-spill guardrails, plus engine spill coverage for `IFS(...)` and `SWITCH(...)` recalculation
- Completed Phase 5 low-risk scalar text helper batch:
  - migrated `CHAR`, `CODE`, and `T` in `src/engine/formula/function-groups/text.ts` onto the shared unary lifting path
  - made `CONCATENATE` / `CONCAT` range-aware by flattening array-like inputs in row-major order into one scalar string instead of top-left scalarizing them
  - landed evaluator coverage plus engine spill / recalc coverage for lifted `CHAR` / `CODE` / `T`, and scalar engine coverage for `CONCAT(A1:B2,"!")`
- Completed Phase 5 Roman numeral follow-up batch:
  - migrated `ARABIC` and `ROMAN` in `src/engine/formula/function-groups/text.ts` onto the shared unary / binary lifting path
  - preserved scalar semantics for scalar-only calls while adding per-cell validation and same-shape `form` handling for `ROMAN(numberArray, formArray)`
  - landed evaluator coverage plus engine spill / recalc coverage for lifted `ARABIC(C1:C4)` and `ROMAN(A1:A4,B1:B4)` behavior
- Completed Phase 5 unary math follow-up batch:
  - added a shared unary approx-number lifting path in `src/engine/formula/function-groups/math.ts`
  - migrated `SQRT`, `SQRTPI`, `SIGN`, `EXP`, `LN`, `LOG10`, `RADIANS`, and `DEGREES`
  - landed evaluator coverage plus engine spill / recalc coverage for lifted unary math arrays and per-cell `#NUM!` behavior
- Completed Phase 5 unary trig follow-up batch:
  - migrated unary trig / inverse trig / hyperbolic / reciprocal trig helpers in `src/engine/formula/function-groups/math.ts` onto the shared unary approx-number lifting path
  - covered `SIN`, `COS`, `TAN`, `SINH`, `COSH`, `TANH`, `SEC`, `CSC`, `COT`, `SECH`, `CSCH`, `COTH`, `ACOS`, `ASIN`, `ATAN`, `ACOT`, `ACOSH`, `ASINH`, `ATANH`, and `ACOTH`
  - landed evaluator coverage plus engine spill / recalc coverage for per-cell `#NUM!` and `#DIV/0!` trig behavior
- Completed Phase 5 binary math follow-up batch:
  - added shared binary numeric and approx-number lifting helpers in `src/engine/formula/function-groups/math.ts`
  - migrated `LOG`, `MOD`, `POWER`, and `QUOTIENT` onto the shared lifting path while preserving scalar default-base, domain, and divide-by-zero behavior
  - landed evaluator coverage plus engine spill / recalc coverage for lifted binary math arrays, per-cell `#NUM!` / `#DIV/0!` behavior, and mismatch `#VALUE!` guardrails
- Completed Phase 5 significance and `ATAN2` math follow-up batch:
  - added a shared ternary approx-number lifting helper in `src/engine/formula/function-groups/math.ts`
  - migrated `ATAN2`, `CEILING`, `CEILING.MATH`, `CEILING.PRECISE`, `ISO.CEILING`, `FLOOR`, `FLOOR.MATH`, `FLOOR.PRECISE`, and `MROUND`
  - landed evaluator coverage plus engine spill / recalc coverage for lifted significance-rounding arrays, optional-argument scalar defaults, per-cell `#NUM!` / `#DIV/0!` behavior, and mismatch `#VALUE!` guardrails
- Current next slice:
  - Phase 5 low-risk integer/combinatorics follow-up for remaining scalar-style math helpers, likely `EVEN`, `ODD`, `FACT`, `FACTDOUBLE`, `COMBIN`, and `COMBINA`, while keeping reducer-style families such as `GCD`, `LCM`, and `MULTINOMIAL` conservative

## Current gap

- The current engine is already array-aware across a meaningful first milestone:
  - comparison operators in expressions such as `A1:A5="x"`
  - arithmetic and concatenation operators `+`, `-`, `*`, `/`, `^`, and `&`
  - explicit shaping functions such as `FILTER`, `SORT`, `TAKE`, `UNIQUE`, `MAP`, and `SCAN`
  - selected scalar families that now lift element-wise:
    - text: `SEARCH`, `FIND`, `LEN`, `LOWER`, `UPPER`, `TRIM`, `CLEAN`, `EXACT`, `LEFT`, `RIGHT`, `MID`, `SUBSTITUTE`, `REPLACE`, `PROPER`, `REPT`, `CHAR`, `CODE`, `T`, `ARABIC`, and `ROMAN`, while `CONCATENATE` / `CONCAT` stay scalar and flatten array-like inputs
    - information: `ISNUMBER`, `ISTEXT`, `ISERROR`, `ISERR`, `ISNA`, `ISBLANK`
    - logical branching: `IF`, `IFERROR`, `IFNA`, `NOT`, `IFS`, and `SWITCH`
    - math/date/conversion: `ABS`, `SQRT`, `SQRTPI`, `SIGN`, `EXP`, `LN`, `LOG`, `LOG10`, `MOD`, `POWER`, `QUOTIENT`, `ATAN2`, `RADIANS`, `DEGREES`, `SIN`, `COS`, `TAN`, `SINH`, `COSH`, `TANH`, `SEC`, `CSC`, `COT`, `SECH`, `CSCH`, `COTH`, `ACOS`, `ASIN`, `ATAN`, `ACOT`, `ACOSH`, `ASINH`, `ATANH`, `ACOTH`, `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `INT`, `TRUNC`, `CEILING`, `CEILING.MATH`, `CEILING.PRECISE`, `ISO.CEILING`, `FLOOR`, `FLOOR.MATH`, `FLOOR.PRECISE`, `MROUND`, `YEAR`, `MONTH`, `DAY`, `VALUE`, `DATEVALUE`, and `TIMEVALUE`
- The remaining parity gap is narrower and more specific:
  - reducer-style logical helpers still intentionally keep their conservative scalar/reducer behavior, especially `AND`, `OR`, and `XOR`
  - advanced non-scalar broadcasting beyond scalar-vs-array / same-shape array-vs-array is still intentionally unsupported
- Representative current evaluator behavior:
  - `LEN(A1:A3)` spills lengths
  - `SEARCH(A5,A1:A3)` spills positions and per-cell `#VALUE!`
  - `ISNUMBER(SEARCH(A5,A1:A3))` spills a Boolean mask
  - `ABS(B1:B3)` and `YEAR(C1:C3)` spill element-wise results
  - `A1:A3&"!"` and `A1:A3+1` spill element-wise results
  - `FILTER(B1:C3,ISNUMBER(SEARCH(A5,A1:A3)),"No Match")` works end to end
  - `LEFT(A1:A3,B1:B3)`, `SUBSTITUTE(A1:A3,D1:D3,E1:E3)`, and `REPT(H1:H3,B1:B3)` now spill element-wise results
  - `CHAR(A1:A4)`, `CODE(B1:B4)`, and `T(C1:C4)` now spill element-wise results
  - `ROMAN(A1:A4,B1:B4)` and `ARABIC(C1:C4)` now spill element-wise results
  - `SQRT(A1:A4)`, `SQRTPI(A1:A4)`, `SIGN(A1:A4)`, `EXP(A1:A4)`, `LN(A1:A4)`, `LOG(A1:A4,B1:B4)`, `LOG10(A1:A4)`, `MOD(D1:D4,E1:E4)`, `POWER(F1:F4,G1:G4)`, `QUOTIENT(H1:H4,I1:I4)`, `ATAN2(A1:A4,B1:B4)`, `CEILING(C1:C4,D1:D4)`, `FLOOR(C1:C4,D1:D4)`, `CEILING.MATH(E1:E4,F1:F4,G1:G4)`, `FLOOR.MATH(E1:E4,F1:F4,G1:G4)`, `CEILING.PRECISE(H1:H4,I1:I4)`, `ISO.CEILING(H1:H4)`, `MROUND(J1:J4,K1:K4)`, `RADIANS(B1:B4)`, and `DEGREES(C1:C4)` now spill element-wise results
  - `SIN(A1:A4)`, `ACOS(C1:C4)`, `COT(B1:B4)`, `SEC(F1:F4)`, `SINH(D1:D4)`, `ACOSH(G1:G4)`, `ATANH(H1:H4)`, and the significance-rounding helpers above now spill element-wise results with per-cell domain and singularity errors
  - `IF(A1:A3>0,B1:B3,C1:C3)`, `IFERROR(VALUE(A1:A3),B1:B3)`, `IFNA(C1:C3,D1:D3)`, `NOT(A1:A4)`, `IFS(A1:A3>0,B1:B3,C1:C3>0,D1:D3,TRUE,E1:E3)`, and `SWITCH(A1:A4,B1:B4,C1:C4,D1:D4,E1:E4,F1:F4)` now spill element-wise results
  - `CONCAT(A1:B2,"!")` stays scalar and flattens the referenced range in row-major order
  - `ROUND(A1:A3,B1:B2)` still returns `#VALUE!` because mismatched non-scalar shapes are intentionally rejected in v1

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

Status: complete for the first milestone target.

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

Implemented in the current codebase:

- targeted evaluator coverage now locks predicate composition, unary text/info/math/date/conversion lifting, operator lifting, and mismatch cases in [`src/engine/formula/__tests__/evaluator.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/__tests__/evaluator.test.ts:1)
- targeted engine coverage now locks spill, resize, recalculation, fallback, and per-cell-error behavior for lifted compositions in [`src/engine/__tests__/engine.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/__tests__/engine.test.ts:1)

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

Status: complete.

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

Implemented in the current codebase:

- [`src/engine/formula/function-groups/text.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/text.ts:1) now lifts `SEARCH`, `FIND`, `LEN`, `LOWER`, `UPPER`, `TRIM`, `CLEAN`, and `EXACT`
- [`src/engine/formula/function-groups/information.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/information.ts:1) now lifts `ISNUMBER`, `ISTEXT`, `ISERROR`, `ISERR`, `ISNA`, and `ISBLANK` without propagating per-cell errors
- [`src/engine/formula/__tests__/evaluator.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/__tests__/evaluator.test.ts:1) now covers lifted predicate composition, unary text lifting, start-position arrays, mismatch errors, and information predicates over error-containing ranges
- [`src/engine/__tests__/engine.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/__tests__/engine.test.ts:1) now covers spilled `FILTER(..., ISNUMBER(SEARCH(...)), "No Match")` behavior, including resize and fallback transitions

### Phase 4: operator and unary numeric/date batch

Status: complete.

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

Implemented in the current codebase:

- [`src/engine/formula/evaluator.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/evaluator.ts:1) now lifts `+`, `-`, `*`, `/`, `^`, and `&` over scalar/array and same-shape array/array operands
- [`src/engine/formula/function-groups/math.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/math.ts:1) now lifts `ABS`, `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `INT`, and `TRUNC`
- [`src/engine/formula/function-groups/date.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/date.ts:1) now lifts `YEAR`, `MONTH`, and `DAY`
- [`src/engine/formula/function-groups/conversion.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/conversion.ts:1) now lifts `VALUE`, `DATEVALUE`, and `TIMEVALUE`
- evaluator and engine coverage now locks arithmetic spill behavior, per-cell division errors, arithmetic-mask `FILTER` composition, `ROUND` with digit arrays, `YEAR` spill recalculation, and per-cell conversion parse errors

### Phase 5: broader parity follow-up

Status: in progress.

With Phases 3 and 4 landed plus the Phase 5 text and both logical branching slices complete, decide whether to continue with:

- reducer-style logical follow-up only if stronger parity evidence justifies it:
  - `AND`
  - `OR`
  - `XOR`
- more math/date functions
- smaller binary numeric follow-up such as `LOG`, `MOD`, `POWER`, and `QUOTIENT`
- more advanced broadcasting if real formulas justify it

This phase should be driven by actual remaining parity gaps, not by a blanket "make everything lift" policy.

Implemented in the current codebase:

- [`src/engine/formula/function-groups/text.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/text.ts:1) now lifts `LEFT`, `RIGHT`, `MID`, `SUBSTITUTE`, `REPLACE`, `PROPER`, `REPT`, `CHAR`, `CODE`, `T`, `ARABIC`, and `ROMAN`, while `CONCATENATE` / `CONCAT` flatten array-like inputs into one scalar result
- [`src/engine/formula/function-groups/math.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/math.ts:1) now lifts `ABS`, `SQRT`, `SQRTPI`, `SIGN`, `EXP`, `LN`, `LOG10`, `RADIANS`, `DEGREES`, `SIN`, `COS`, `TAN`, `SINH`, `COSH`, `TANH`, `SEC`, `CSC`, `COT`, `SECH`, `CSCH`, `COTH`, `ACOS`, `ASIN`, `ATAN`, `ACOT`, `ACOSH`, `ASINH`, `ATANH`, `ACOTH`, `ROUND`, `ROUNDUP`, `ROUNDDOWN`, `INT`, and `TRUNC`
- [`src/engine/formula/function-groups/logical.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/logical.ts:1) now lifts `IF`, `IFERROR`, `IFNA`, `NOT`, `IFS`, and `SWITCH` while preserving scalar laziness for scalar-only logical branching calls
- [`src/engine/formula/array-lifting.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/array-lifting.ts:1) now includes `liftQuaternary(...)` for shared 4-operand element-wise mapping
- [`src/engine/formula/__tests__/evaluator.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/__tests__/evaluator.test.ts:1) now covers the remaining text helper batches plus both logical branching batches, lifted unary math and trig follow-up coverage, mismatch `#VALUE!`, scalar laziness, reducer non-spill guardrails, and `CONCAT` range flattening
- [`src/engine/__tests__/engine.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/__tests__/engine.test.ts:1) now covers spilled `LEFT(A1:A3,B1:B3)`, `CHAR(A1:A4)`, `CODE(B1:B4)`, `T(C1:C4)`, `ROMAN(A1:A4,B1:B4)`, `ARABIC(C1:C4)`, `SQRT(A1:A4)`, `LN(A1:A4)`, `RADIANS(B1:B4)`, `DEGREES(C1:C4)`, `SIN(A1:A4)`, `ACOS(C1:C4)`, `COT(B1:B4)`, `SEC(F1:F4)`, `SINH(D1:D4)`, `ACOSH(G1:G4)`, `ATANH(H1:H4)`, `IF(A1:A3>0,B1:B3,C1:C3)`, `IFS(...)`, and `SWITCH(...)` recalculation plus scalar `CONCAT` range behavior

## Suggested code touch points

- core evaluator/coercion:
  - [`src/engine/formula/evaluator.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/evaluator.ts:1)
  - [`src/engine/formula/coercion.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/coercion.ts:1)
  - [`src/engine/formula/reference-value.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/reference-value.ts:1)
- shared helper module now in place:
  - [`src/engine/formula/array-lifting.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/array-lifting.ts:1)
- first function families already migrated:
  - [`src/engine/formula/function-groups/text.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/text.ts:1)
  - [`src/engine/formula/function-groups/information.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/information.ts:1)
- remaining follow-up candidates:
  - [`src/engine/formula/function-groups/text.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/text.ts:1)
  - [`src/engine/formula/function-groups/logical.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/logical.ts:1)
  - [`src/engine/formula/function-groups/math.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/math.ts:1)
  - [`src/engine/formula/function-groups/date.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/date.ts:1)
  - [`src/engine/formula/function-groups/conversion.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/function-groups/conversion.ts:1)

## Testing plan

Any engine behavior change here must be validated with headless tests in `src/engine/__tests__/` per repo guidance, plus focused evaluator coverage in `src/engine/formula/__tests__/`.

Already completed coverage:

- [`src/engine/formula/__tests__/array-lifting.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/__tests__/array-lifting.test.ts:1) now covers scalar preservation, scalar/array broadcasting, same-shape validation, computed-array construction, default per-cell error propagation, ternary opt-out behavior, and quaternary mappings
- [`src/engine/formula/__tests__/coercion.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/__tests__/coercion.test.ts:1) now covers the split between `CellValue` coercion and `FormulaResult` scalarization
- [`src/engine/formula/__tests__/evaluator.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/__tests__/evaluator.test.ts:1) now covers lifted Phase 3 text/info formulas, Phase 5 text/logical formulas, lifted operators, unary/binary/ternary math/date/conversion helpers, unary trig helpers, mismatch `#VALUE!` behavior, arithmetic `FILTER` masks, scalar `IF` laziness, and per-cell conversion/validation errors
- [`src/engine/__tests__/engine.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/__tests__/engine.test.ts:1) now covers lifted comparison/operator/math/date/conversion spill behavior plus Phase 5 text/logical spill behavior, including `FILTER(..., ISNUMBER(SEARCH(...)))`, arithmetic division errors, `ROUND` spill recalculation, `YEAR` spill recalculation, `ATAN2(A1:A4,B1:B4)` / `CEILING(C1:C4,D1:D4)` / `CEILING.MATH(E1:E4,F1:F4,G1:G4)` / `MROUND(J1:J4,K1:K4)` recalculation, `LEFT(A1:A3,B1:B3)` recalculation, `CHAR(A1:A4)` / `CODE(B1:B4)` / `T(C1:C4)` / `ROMAN(A1:A4,B1:B4)` / `ARABIC(C1:C4)` recalculation, `SIN(A1:A4)` / `ACOS(C1:C4)` / `COT(B1:B4)` / `SEC(F1:F4)` / `SINH(D1:D4)` / `ACOSH(G1:G4)` / `ATANH(H1:H4)` recalculation, scalar `CONCAT` range behavior, `IF(A1:A3>0,B1:B3,C1:C3)` recalculation, and per-cell validation / logical branch behavior

### A. Evaluator tests

Coverage now includes focused assertions in [`src/engine/formula/__tests__/evaluator.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/formula/__tests__/evaluator.test.ts:1) for:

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

Coverage now includes end-to-end assertions in [`src/engine/__tests__/engine.test.ts`](/Users/yelouafi/cod/demos/msheet/src/engine/__tests__/engine.test.ts:1) for:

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

Status: complete.

- migrated `SEARCH`, `FIND`, and the selected text/info predicates
- landed the `FILTER(..., ISNUMBER(SEARCH(...)), ...)` end-to-end scenario
- validated spill behavior through evaluator and engine tests

### PR 3: operator and numeric/date batch

Status: complete.

- lifted `&` and arithmetic operators
- lifted the first unary numeric/date/conversion helpers
- added mismatch/error coverage plus per-cell operator/conversion error assertions

### PR 4: follow-up parity batch

Status: in progress.

- landed the highest-value remaining text helper batch: `LEFT`, `RIGHT`, `MID`, `SUBSTITUTE`, `REPLACE`, `PROPER`, and `REPT`
- added shared quaternary lifting support plus focused evaluator/engine coverage for mismatch and per-cell validation behavior
- landed the first logical batch: `IF`, `IFERROR`, `IFNA`, and `NOT`, while preserving scalar `IF` laziness
- landed the second logical branching batch: `IFS` and `SWITCH`, while keeping `AND` / `OR` / `XOR` conservative
- landed the low-risk scalar text helper batch: lifted `CHAR` / `CODE` / `T` plus scalar range-aware `CONCATENATE` / `CONCAT`
- landed the Roman numeral follow-up batch: lifted `ARABIC` / `ROMAN`
- landed the unary math follow-up batch: `SQRT`, `SQRTPI`, `SIGN`, `EXP`, `LN`, `LOG10`, `RADIANS`, and `DEGREES`
- landed the unary trig follow-up batch: `SIN`, `COS`, `TAN`, `SINH`, `COSH`, `TANH`, `SEC`, `CSC`, `COT`, `SECH`, `CSCH`, `COTH`, `ACOS`, `ASIN`, `ATAN`, `ACOT`, `ACOSH`, `ASINH`, `ATANH`, and `ACOTH`
- next follow-up should stay in the math family, likely on a smaller binary numeric batch such as `LOG`, `MOD`, `POWER`, and `QUOTIENT`

## Exit criteria for the first milestone

Status: complete.

The first milestone is done when all of the following are true:

- `SEARCH`, `ISNUMBER`, and `FILTER` compose the way Excel users expect for a column predicate
- text/info lifting over ranges returns computed arrays instead of top-left scalarization
- scalar-vs-array and same-shape array-vs-array function calls work for the initial batch
- mismatched non-scalar shapes yield `#VALUE!`
- engine spill behavior is covered end to end for at least one lifted composition formula
- reducers and existing shaping/reference-return functions do not regress

## Recommended next coding step

Start the next Phase 5 sub-slice outside the text family, and keep it narrow and test-driven.

Concrete next move:

1. Add failing evaluator and engine tests for the next small binary numeric cluster that still scalarizes, likely `LOG`, `MOD`, `POWER`, and `QUOTIENT`.
2. Keep reducer-style logical helpers such as `AND` / `OR` / `XOR` conservative unless we have stronger parity evidence.
3. Keep the batch narrow and same-shape/scalar-broadcast only; do not reopen broader broadcasting rules just to land binary numeric parity.

Why this is the right next slice:

- it reuses the same lifting pattern we just landed in math without reopening reducers or broadcasting
- it keeps reducer-style logical semantics explicit instead of accidentally broadening them under a blanket lifting policy
- it keeps the next review small enough to reason about function-by-function semantics and reducer guardrails

## Notes

- The main design trap here is changing scalar coercion globally; that would create hard-to-predict regressions in existing reducers and scalar functions.
- The safest path is explicit, opt-in lifting per function family.
- The long-term payoff is bigger than one feature: this phase improves parity for many already-implemented functions and makes the current dynamic-array platform feel coherent instead of special-cased.
