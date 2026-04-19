# PRD: Formula Expansion Easy Wins

## Purpose

This document is a handoff plan for adding a meaningful slice of missing Excel-compatible worksheet functions to `msheet` without blowing up scope, semantic risk, or agent coordination cost.

The target audience is another AI coding assistant (or a human pairing with one). The plan is intentionally optimized for:

- easy wins only
- deterministic headless validation
- clean batch ownership
- parallel execution with minimal merge conflict risk

## Context

`FORMULA_GAP_REPORT.md` shows a large long-tail backlog, but the repo already has strong formula infrastructure:

- function-group modules split by domain
- deterministic conformity harness under `src/engine/formula/__tests__/conformity-audit/`
- detailed unsupported-function evidence docs with vendor-grounded candidate cases
- dynamic-array, coercion, lookup, criteria, and lifting foundations already in place

That means the next best move is not "pick the biggest missing categories". It is:

1. pick functions with low semantic ambiguity
2. group them by existing code seams
3. require conformity-grade tests from day one
4. defer shared doc rollups to a final integration pass

## Goals

- Add roughly 40 low-risk functions in 5 feature batches.
- Keep every batch small enough for one agent to finish within a normal context window.
- Make batches parallelizable by assigning each one a primary function-group owner.
- Keep parity work headless-first and conformity-test-first.
- Prefer Excel semantics when Excel and Google differ.

## Non-Goals

- Host-coupled or service-coupled functions such as `FORMULATEXT`, `CELL`, `INFO`, `SHEETS`, `GETPIVOTDATA`, `RTD`, `STOCKHISTORY`, `TRANSLATE`, and import/web functions.
- Heavy numerical families with higher implementation risk: distributions, regressions, Bessel/error functions, financial/securities, database functions, matrix inverse/determinant/multiply.
- Locale-heavy formatting work with a larger contract surface such as `TEXT`.
- Regex-family work until the regex flavor decision is explicit.
- Google display-format `TO_*` functions, which are already out of roadmap scope.

## Guardrails

- Any engine behavior change must be covered by headless tests.
- Prefer the conformity harness over ad hoc tests.
- Every function in scope needs, at minimum:
  - 1 happy-path case
  - 1 documented error/edge case
  - 1 range/array/coercion case when relevant
- If a batch introduces a new conformity audit doc/test file pair, the shared coverage-gate wiring should be updated in the final integration pass, not independently in parallel branches.
- Do not update `FORMULA_GAP_REPORT.md` in parallel feature branches. Roll it forward once all batch branches have landed.

## Parallelization Strategy

Feature work is split by primary write scope:

- `conversion.ts`
- `math.ts`
- `lookup.ts`
- `text.ts`
- `aggregates.ts`

Each batch owner should avoid editing these shared roll-up files during parallel implementation:

- `FORMULA_GAP_REPORT.md`
- `src/engine/formula/__tests__/conformity-audit/coverage-gate.test.ts`
- unsupported evidence docs outside the batch's own newly-created audit docs

Those shared files should be updated once in a final integration sweep.

## Batch Summary

| Batch | Priority | Primary Owner | Function Count | Why This Is An Easy Win |
| --- | --- | --- | ---: | --- |
| 1. Conversion + Base Encoding | P1 | `src/engine/formula/function-groups/conversion.ts` | 13 | Reuses existing `BASE` / `DECIMAL`, numeric parsing, and coercion helpers |
| 2. Bitwise + Step Helpers | P1 | `src/engine/formula/function-groups/math.ts` | 7 | Pure scalar numeric functions with tight documented contracts |
| 3. Lookup / Array Helpers | P2 | `src/engine/formula/function-groups/lookup.ts` | 3 | Builds on existing array/reference helpers and spill infrastructure |
| 4. Text Representation | P2 | `src/engine/formula/function-groups/text.ts` | 2 | Mostly formatting/serialization over existing scalar + array behavior |
| 5. Aggregate / Statistical Core | P1 | `src/engine/formula/function-groups/aggregates.ts` | 15 | Reuses criteria engine, aggregate traversal, and numeric collection patterns |

## Batch 1: Conversion + Base Encoding

### Functions

- `NUMBERVALUE`
- `BIN2DEC`
- `BIN2HEX`
- `BIN2OCT`
- `DEC2BIN`
- `DEC2HEX`
- `DEC2OCT`
- `HEX2BIN`
- `HEX2DEC`
- `HEX2OCT`
- `OCT2BIN`
- `OCT2DEC`
- `OCT2HEX`

### Why this batch

- `NUMBERVALUE` fits naturally beside `VALUE`, `DATEVALUE`, `TIMEVALUE`.
- The base-conversion family should share helpers with existing `BASE` and `DECIMAL`.
- The contracts are precise and heavily pattern-based, which makes them agent-friendly.

### Primary write scope

- `src/engine/formula/function-groups/conversion.ts`
- `src/engine/formula/__tests__/conformity-audit/batch-2-conversion-date.test.ts`
- `src/engine/formula/__tests__/conformity-audit/batch-10-engineering-base-conversion.test.ts` (new)
- `docs/formula-function-conformity-audit/batch-10-engineering-base-conversion.md` (new)

### Success criteria

- `NUMBERVALUE` matches documented separator, whitespace, empty-string, and trailing-percent behavior.
- The 12 base-conversion functions match Excel's documented two's-complement ranges and `places` rules.
- Positive and negative conversion paths both have exact error-code coverage.
- No function silently accepts out-of-range inputs that Excel rejects.
- All functions are reachable through the registry and work through the regular evaluator path.

### Required tests

- `NUMBERVALUE`: explicit decimal/group separators, omitted separators, repeated `%`, invalid separator order, empty string.
- Base conversions: happy path, negative two's-complement case, out-of-range case, invalid digit case, `places` too small, `places` ignored for negatives.
- At least one round-trip sanity case per base family, such as `DEC2HEX` -> `HEX2DEC`.

### Notes

- Keep base-conversion helpers shared and table-driven where possible.
- Do not fold in `DOLLAR`, `FIXED`, or `TEXT` here; they are materially riskier because of locale/format-string behavior.

## Batch 2: Bitwise + Step Helpers

### Functions

- `BITAND`
- `BITOR`
- `BITXOR`
- `BITLSHIFT`
- `BITRSHIFT`
- `DELTA`
- `GESTEP`

### Why this batch

- These are isolated scalar functions with well-scoped numeric contracts.
- They belong naturally in the math group and have almost no spill/shape ambiguity.
- The range checks are stricter than the implementations, not algorithmically deep.

### Primary write scope

- `src/engine/formula/function-groups/math.ts`
- `src/engine/formula/__tests__/conformity-audit/batch-11-engineering-bitwise-step.test.ts` (new)
- `docs/formula-function-conformity-audit/batch-11-engineering-bitwise-step.md` (new)

### Success criteria

- Bitwise functions enforce Excel's integer-only, non-negative, `<= 2^48 - 1` contract.
- Shift functions honor negative shifts by flipping direction.
- `DELTA` and `GESTEP` return numeric `1` / `0`, not booleans.
- All documented `#NUM!` vs `#VALUE!` boundaries are covered.

### Required tests

- Valid bitwise happy paths with small integers.
- Rejection of negative inputs, non-integers, and out-of-range integers.
- Shift-direction tests for positive and negative shift amounts.
- `DELTA` default second-argument behavior.
- `GESTEP` default threshold behavior and equality edge.

### Notes

- Avoid mixing in `ERF*`, `BESSEL*`, or `CONVERT`; those are a very different complexity class.

## Batch 3: Lookup / Array Helpers

### Functions

- `ADDRESS`
- `MUNIT`
- `TRIMRANGE`

### Why this batch

- `ADDRESS` is a pure reference-formatting function with low semantic risk.
- `MUNIT` is a straightforward dynamic-array constructor.
- `TRIMRANGE` builds directly on existing array-like and spill infrastructure.

### Primary write scope

- `src/engine/formula/function-groups/lookup.ts`
- `src/engine/formula/__tests__/conformity-audit/batch-5-lookup-arrays.test.ts`
- `docs/formula-function-conformity-audit/batch-5-lookup-arrays.md`

### Success criteria

- `ADDRESS` supports `abs_num`, A1 vs R1C1 mode, and sheet quoting rules.
- `MUNIT(n)` returns an `n x n` identity matrix and errors correctly for non-positive dimensions.
- `TRIMRANGE` trims only blank edges, preserves interior blanks, and treats `""` as non-blank per Excel semantics.
- Array results spill through the existing engine without bespoke UI handling.

### Required tests

- `ADDRESS`: default absolute form, mixed/relative forms, R1C1 mode, quoted sheet names, invalid `abs_num`.
- `MUNIT`: happy path matrix, zero/negative dimension error, composition sanity with existing array functions.
- `TRIMRANGE`: leading/trailing trim, one-sided trim flags, fully blank range error, `""`-cell non-blank behavior.

### Notes

- Do not pull in `LOOKUP`, `AREAS`, `GROUPBY`, or `PIVOTBY`; they expand scope too much.

## Batch 4: Text Representation

### Functions

- `VALUETOTEXT`
- `ARRAYTOTEXT`

### Why this batch

- Both functions are serialization/representation helpers and fit naturally in the text group.
- `VALUETOTEXT` exercises scalar/error handling; `ARRAYTOTEXT` exercises array serialization.
- The implementation can reuse existing coercion and array iteration paths.

### Primary write scope

- `src/engine/formula/function-groups/text.ts`
- `src/engine/formula/__tests__/conformity-audit/batch-4-text.test.ts`
- `docs/formula-function-conformity-audit/batch-4-text.md`

### Success criteria

- `VALUETOTEXT` supports concise vs strict modes and preserves the documented error behavior difference between modes.
- `ARRAYTOTEXT` supports concise vs strict output and rejects invalid format flags.
- String quoting/escaping is deterministic and parseable in strict mode.
- Array serialization is row-major and stable for mixed scalar types.

### Required tests

- `VALUETOTEXT`: text, number, boolean, error input, invalid format flag.
- `ARRAYTOTEXT`: concise 2-D output, strict 2-D output, scalar input, invalid format flag.
- At least one case where strict mode differs materially from concise mode.

### Notes

- Leave regex functions and `TRANSLATE` out of this batch.

## Batch 5: Aggregate / Statistical Core

### Functions

- `AVERAGEA`
- `MAXA`
- `MINA`
- `MAXIFS`
- `MINIFS`
- `MEDIAN`
- `LARGE`
- `SMALL`
- `MODE`
- `MODE.SNGL`
- `RANK`
- `RANK.EQ`
- `RANK.AVG`
- `SUMPRODUCT`
- `PERCENTOF`

### Why this batch

- The repo already has the hard parts needed here: aggregate traversal, criteria parsing, wildcard handling, and numeric collection.
- These functions are widely useful and lower risk than distribution/regression work.
- The biggest correctness risk is coercion policy, which is exactly what the current aggregate helpers already centralize.

### Primary write scope

- `src/engine/formula/function-groups/aggregates.ts`
- `src/engine/formula/__tests__/conformity-audit/batch-12-statistics-core.test.ts` (new)
- `docs/formula-function-conformity-audit/batch-12-statistics-core.md` (new)

### Success criteria

- The `A` variants implement Excel's reference-vs-direct-argument coercion rules exactly enough to satisfy the documented cases.
- `MAXIFS` / `MINIFS` reuse existing criteria semantics, including wildcard handling and no-match returning `0`.
- Order-statistics functions (`MEDIAN`, `LARGE`, `SMALL`, `MODE*`, `RANK*`) handle ties and empty/no-match cases with Excel-compatible error codes.
- `SUMPRODUCT` enforces exact shape matching and treats text/blank cells as `0`.
- `PERCENTOF` behaves like `SUM(subset) / SUM(all)` and returns `#DIV/0!` when the denominator sum is zero.

### Required tests

- `AVERAGEA` / `MAXA` / `MINA`: direct args vs referenced ranges, booleans, text, empty cells.
- `MAXIFS` / `MINIFS`: happy path, wildcard criterion, shape mismatch, no-match `0`.
- `MEDIAN`: odd/even count, no numeric data.
- `LARGE` / `SMALL`: valid `k`, truncated non-integer `k`, out-of-range `k`.
- `MODE` / `MODE.SNGL`: repeated values, tie behavior, no duplicate `#N/A`.
- `RANK` / `RANK.EQ` / `RANK.AVG`: ascending vs descending, tie behavior.
- `SUMPRODUCT`: standard happy path, shape mismatch, text/blank-to-zero behavior.
- `PERCENTOF`: scalar case, range case, zero-denominator case.

### Notes

- Exclude `MODE.MULT`, percentile/quartile/percentrank interpolation, and distribution functions from this batch.

## Final Integration Pass

After feature branches are merged, run one integration-only sweep:

1. Update `src/engine/formula/__tests__/conformity-audit/coverage-gate.test.ts` for any newly-added batch docs/tests.
2. Move implemented function rows from `docs/formula-function-unsupported/*` into the relevant conformity-audit docs.
3. Update `FORMULA_GAP_REPORT.md` counts, function lists, and any category summaries affected by the landed work.
4. Run the full relevant test surface:
   - `npm run test:formula-conformity`
   - `npm test`

## Recommended Execution Order

If only one agent is available:

1. Batch 1
2. Batch 5
3. Batch 2
4. Batch 3
5. Batch 4

If multiple agents are available:

- Run Batches 1, 2, 3, 4, and 5 in parallel.
- Keep the final integration pass single-owner.

## Explicitly Deferred Easy-ish Work

These are reasonable follow-ons, but not part of this PRD because they either widen scope or reduce parallel cleanliness:

- `DOLLAR`, `FIXED`
- `TEXT`
- `MODE.MULT`
- `PERCENTILE*`, `QUARTILE*`, `PERCENTRANK*`
- `LOOKUP`
- `ARRAY_CONSTRAIN`, `FLATTEN`, `SPLIT`, `JOIN`
- `SUMX2MY2`, `SUMX2PY2`, `SUMXMY2`

