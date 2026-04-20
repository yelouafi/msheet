# PRD: Easy-Win Excel Function Expansion

## Summary

This document defines a handoff-ready plan for expanding `msheet`'s Excel-compatible formula surface with a small number of high-yield batches that are:

- grounded in the current canonical backlog in `FORMULA_GAP_REPORT.md`
- sized to fit a single coding agent context window
- test-first and conformity-driven
- parallelizable across subagents with minimal merge pain

The initial wave deliberately targets easy wins: pure headless functions with deterministic contracts, limited host coupling, and strong reuse potential in the existing engine.

Status update (2026-04-20):

- Batches 13-18 from this plan are now implemented.
- Their dedicated conformity files under `src/engine/formula/__tests__/conformity-audit/function-groups/` are currently green.
- Keep this PRD as historical sizing/scope context for future waves; use `FORMULA_GAP_REPORT.md` plus the batch evidence docs for live parity status.

## Goals

- Add a focused first wave of missing Excel functions that are common, deterministic, and feasible in the current headless engine.
- Require every function addition to land with deterministic conformity-harness coverage and targeted headless engine tests where needed.
- Organize work so multiple agents can implement different batches in parallel without fighting over the same large files.
- Keep the roadmap anchored to Excel semantics first, with Google-specific or UI-coupled behavior explicitly out of scope for this wave.

## Non-Goals

- Host-coupled or external functions such as `RTD`, `STOCKHISTORY`, `GETPIVOTDATA`, `WEBSERVICE`, and `IMPORT*`.
- UI/rendering-only functions or behaviors.
- Database functions.
- Bond/securities financial functions.
- Large dynamic-array surfaces such as `GROUPBY` and `PIVOTBY`.
- Complex-number families and large unit-conversion catalogs in the first wave.
- Re-opening already implemented functions unless required by the new batch tests.

## Hard Constraints

- Engine logic must stay self-contained under `src/engine/`.
- Every function change must be backed by headless tests. Prefer deterministic cases under `src/engine/formula/__tests__/conformity-audit/function-groups/`.
- Use Microsoft support docs as the default contract source. Use Google docs only when Microsoft is missing or when a function is explicitly Google-only.
- For locale-sensitive formatting/parsing, use the repo's accepted browser/`Intl` + override policy rather than chasing OS-specific Excel quirks.
- Do not rely on UI/browser tests for formula parity unless a function is explicitly host-coupled.

## Delivery Strategy

### Why these batches

The existing function groups are broad, and `aggregates.ts` in particular is already large. To keep subagent work parallelizable, each batch should prefer a dedicated new function-group file instead of expanding a shared catch-all file.

Recommended pattern:

- add one new function-group file per batch
- add one new conformity audit test file per batch under `src/engine/formula/__tests__/conformity-audit/function-groups/`
- add one new conformity evidence doc per batch
- keep `functions.ts`, `coverage-gate.test.ts`, and `FORMULA_GAP_REPORT.md` as integration-owner files
- keep the broader `runtime/`, `language/`, and `parity/` test folders untouched unless the batch actually changes shared evaluator/parser behavior

### Integration-owner rule

If batches are implemented in parallel, one final integration pass should own:

- wiring new imports into `src/engine/formula/functions.ts`
- extending `src/engine/formula/__tests__/conformity-audit/coverage-gate.test.ts`
- updating `FORMULA_GAP_REPORT.md` counts and category rows
- resolving any tiny merge conflicts in shared helper files
- wiring new batch test filenames into the coverage-gate `function-groups` manifest

Important repo hygiene note:

- The conformity suite is now organized into `function-groups/`, `runtime/`, `language/`, and `parity/`. New formula-surface batches should add their conformity coverage under `function-groups/` and extend the coverage-gate batch manifest there.

## Test Policy

Every batch must satisfy all of the following:

1. Add a new conformity audit file under `src/engine/formula/__tests__/conformity-audit/function-groups/`.
2. Add a matching evidence doc under `docs/formula-function-conformity-audit/`.
3. Add at least one direct mention of every new function in the matching audit test file so the coverage gate can see it.
4. Cover happy path, argument-count validation, core error contract, and at least one edge case per function.
5. Add array-lifting or spill cases only when the vendor contract is clear or when `msheet` intentionally defines the lifting policy.
6. Run the new batch file directly, then run the full conformity suite. If shared helpers changed, also run the broader engine suite.

IMPORTANT NOTE:

- It is prohibited to tweak, weaken, skip, relocate, or delete engine tests in order to make the suite pass.
- Do not change expected values, reduce assertion strength, broaden tolerances, convert tests to `it.skip` / `it.fails`, move tests into excluded lanes, or narrow test commands just to get green CI.
- The engine tests are the contract and the north star. Implement the engine to satisfy the tests, not the other way around.
- The only acceptable reason to change a test expectation is that the vendor contract, product decision, or source evidence was wrong or changed; in that case, update the supporting docs and explain the reason explicitly in the same change.

Initial TDD note:

- Planned-but-unimplemented batch expectations should live directly in their target `src/engine/formula/__tests__/conformity-audit/function-groups/` files.
- Those tests are expected to fail until implementation lands; that red state is intentional and acts as the batch north star.
- As each batch is implemented, keep the tests in place and make them pass rather than moving them out to a separate lane.

Suggested minimum per-function coverage:

- `3` cases for simple aliases or wrappers
- `4-5` cases for scalar math/statistics/financial functions
- `5-7` cases for locale-sensitive, interpolation-based, or sign-convention-sensitive functions

Use these commands:

```sh
npx vitest run src/engine/formula/__tests__/conformity-audit/function-groups/<new-batch-test-file>
npm run test:formula:conformity
npm run test:formula
npm test
```

## Batch Plan

### Batch 13: Formatting Text

Scope:

- `TEXT`
- `DOLLAR`
- `FIXED`

Why this is an easy win:

- High user value.
- Backed by existing display-format parser/compiler infrastructure.
- Self-contained write scope with no new workbook model needs.

Recommended write scope:

- `src/engine/formula/function-groups/formatting.ts` (new)
- `src/engine/formula/functions.ts`
- `src/engine/formula/__tests__/conformity-audit/function-groups/formatting.test.ts` (new)
- `docs/formula-function-conformity-audit/batch-13-formatting.md` (new)
- Optional helper touch points only if needed:
  - `src/engine/display-format.ts`
  - `src/engine/display-format-compiler.ts`

Success criteria:

- `TEXT` formats numeric, percent, and date serial inputs into text under a deterministic `en-US` audit context.
- `DOLLAR` and `FIXED` return text, not numbers, and respect rounding and negative-decimal behavior.
- Invalid format strings or invalid coercions return Excel-style errors instead of silent fallbacks.
- Locale-sensitive tests pin context explicitly.

### Batch 14: Statistics Regression and Dispersion

Scope:

- `VAR`
- `VAR.P`
- `VAR.S`
- `VARP`
- `STDEV`
- `STDEV.P`
- `STDEV.S`
- `STDEVP`
- `COVAR`
- `COVARIANCE.P`
- `COVARIANCE.S`
- `CORREL`
- `PEARSON`
- `RSQ`
- `SLOPE`
- `INTERCEPT`
- `STEYX`

Why this is an easy win:

- Pure numeric reducers with well-documented formulas.
- Many functions are aliases or divisor variants.
- No host coupling and no spill engine changes required.

Recommended write scope:

- `src/engine/formula/function-groups/statistics-regression.ts` (new)
- `src/engine/formula/functions.ts`
- `src/engine/formula/__tests__/conformity-audit/function-groups/statistics-regression.test.ts` (new)
- `docs/formula-function-conformity-audit/batch-14-statistics-regression.md` (new)

Success criteria:

- Sample vs population divisor rules match Excel exactly.
- Alias pairs share behavior where Microsoft documents them as equivalent.
- Range length mismatch and zero-variance paths return documented Excel errors.
- Direct numeric fixtures match the published formulas within a tight tolerance.

### Batch 15: Statistics A-Variants and Descriptive Reducers

Scope:

- `VARA`
- `VARPA`
- `STDEVA`
- `STDEVPA`
- `AVEDEV`
- `DEVSQ`
- `GEOMEAN`
- `HARMEAN`
- `STANDARDIZE`
- `SKEW`
- `SKEW.P`
- `KURT`
- `TRIMMEAN`

Why this is an easy win:

- Still pure headless math.
- Clear shared coercion rules for A-variants.
- Good value without opening distribution/inverse-statistics complexity.

Recommended write scope:

- `src/engine/formula/function-groups/statistics-descriptive.ts` (new)
- `src/engine/formula/functions.ts`
- `src/engine/formula/__tests__/conformity-audit/function-groups/statistics-descriptive.test.ts` (new)
- `docs/formula-function-conformity-audit/batch-15-statistics-descriptive.md` (new)

Success criteria:

- A-variants coerce `TRUE=1`, `FALSE=0`, and text to `0` in both inline args and ranges where Excel does.
- `GEOMEAN` and `HARMEAN` reject invalid domains with Excel-style errors.
- `STANDARDIZE` matches the documented formula and rejects zero standard deviation.
- `SKEW`, `SKEW.P`, `KURT`, and `TRIMMEAN` match Excel semantics on representative fixture sets.

### Batch 16: Statistics Percentiles and Rank Interpolation

Scope:

- `PERCENTILE`
- `PERCENTILE.INC`
- `PERCENTILE.EXC`
- `PERCENTRANK`
- `PERCENTRANK.INC`
- `PERCENTRANK.EXC`
- `QUARTILE`
- `QUARTILE.INC`
- `QUARTILE.EXC`

Why this is an easy win:

- High-value analytical functions.
- Tight conceptual scope around sorting and interpolation.
- Easy to validate with deterministic fixtures from vendor docs.

Recommended write scope:

- `src/engine/formula/function-groups/statistics-percentiles.ts` (new)
- `src/engine/formula/functions.ts`
- `src/engine/formula/__tests__/conformity-audit/function-groups/statistics-percentiles.test.ts` (new)
- `docs/formula-function-conformity-audit/batch-16-statistics-percentiles.md` (new)

Success criteria:

- Inclusive vs exclusive percentile behavior is clearly separated and tested.
- Legacy aliases (`PERCENTILE`, `QUARTILE`) map to the documented modern semantics.
- Boundary conditions around `k`, empty data, and too-small samples return the correct Excel errors.
- Interpolation cases use deterministic expected values with tolerance checks where appropriate.

### Batch 17: Math Special Functions

Scope:

- `ERF`
- `ERF.PRECISE`
- `ERFC`
- `ERFC.PRECISE`
- `GAMMALN`
- `GAMMALN.PRECISE`

Why this is an easy win:

- Small, self-contained numeric family.
- No workbook-model dependencies.
- Good leverage for later statistical distributions.

Recommended write scope:

- `src/engine/formula/function-groups/math-special.ts` (new)
- `src/engine/formula/functions.ts`
- `src/engine/formula/__tests__/conformity-audit/function-groups/math-special.test.ts` (new)
- `docs/formula-function-conformity-audit/batch-17-math-special.md` (new)

Success criteria:

- Functions return numerically stable results for documented example inputs.
- Domain errors return `#NUM!` where Excel specifies it.
- Legacy and precise variants follow Microsoft's documented relationship.
- Tolerance policy is explicit in tests for floating-point comparisons.

### Batch 18: Financial Foundations

Scope:

- `PV`
- `FV`
- `PMT`
- `NPER`
- `RRI`
- `FVSCHEDULE`
- `SLN`
- `SYD`
- `DOLLARDE`
- `DOLLARFR`

Why this is an easy win:

- Strong user value with no securities-date complexity.
- Mostly closed-form formulas.
- Cleanly isolated in a new financial group file.

Recommended write scope:

- `src/engine/formula/function-groups/financial.ts` (new)
- `src/engine/formula/functions.ts`
- `src/engine/formula/__tests__/conformity-audit/function-groups/financial-foundations.test.ts` (new)
- `docs/formula-function-conformity-audit/batch-18-financial-foundations.md` (new)

Success criteria:

- Cash-flow sign conventions are documented and tested explicitly.
- Zero-rate branches for `PV`, `FV`, `PMT`, and `NPER` behave correctly.
- Fractional-dollar conversions and depreciation functions honor Excel rounding and argument validation.
- No date-basis or bond-calendar logic is introduced in this batch.

## Suggested Execution Order

If running with a single agent:

1. Batch 13
2. Batch 14
3. Batch 15
4. Batch 16
5. Batch 17
6. Batch 18

If running with multiple subagents:

- Start Batch 13, Batch 14, Batch 17, and Batch 18 first.
- Start Batch 15 and Batch 16 once the integration owner confirms the new statistical batch-file pattern is stable.
- Merge through a single integration owner to avoid churn in `functions.ts`, `coverage-gate.test.ts`, and `FORMULA_GAP_REPORT.md`.

## Out-of-Scope Backlog for a Later Wave

These remain good candidates, but are intentionally excluded from this easy-win PRD:

- `LOOKUP`
- `FORMULATEXT`
- `AREAS`
- `ISOMITTED`
- `CONVERT`
- complex-number functions (`COMPLEX`, `IM*`)
- matrix functions (`MMULT`, `MDETERM`, `MINVERSE`)
- distribution and inverse-distribution families
- database, web, and host-coupled functions

## Source Docs to Use During Implementation

- `FORMULA_GAP_REPORT.md`
- `docs/formula-function-unsupported/conversion-parsing.md`
- `docs/formula-function-unsupported/stat-1-descriptives-rank.md`
- `docs/formula-function-unsupported/stat-4-regression-forecast-variance.md`
- `docs/formula-function-unsupported/stat-2-distributions-a.md`
- `docs/formula-function-unsupported/fin-1-tvm-cashflow.md`
- `docs/formula-function-unsupported/fin-2-depreciation.md`
