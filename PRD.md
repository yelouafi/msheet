# Excel Function Expansion PRD

Historical note: this PRD is now an archived delivery plan. The 8 planned batches (`32-39`) have shipped; current status and parity consequences live in [FORMULA_GAP_REPORT.md](./FORMULA_GAP_REPORT.md) and the corresponding batch docs under [docs/formula-function-conformity-audit/](./docs/formula-function-conformity-audit/).

## Purpose

This document turns [FORMULA_GAP_REPORT.md](./FORMULA_GAP_REPORT.md) into an execution-ready plan for the next wave of Excel-function support in `msheet`.

It is written as a handoff for another coding assistant. The goal is to keep the work:

- Excel-first
- headless-test-driven
- batchable into single-agent-sized chunks
- safe to parallelize across a small set of subagents

This PRD intentionally caps the first wave at **8 batches**. That is enough surface area to move the gap meaningfully without creating a vague "implement everything" backlog that is too large for one agent context window.

## Sources Of Truth

- Planning scope: [FORMULA_GAP_REPORT.md](./FORMULA_GAP_REPORT.md)
- Unsupported-function evidence: [docs/formula-function-unsupported/README.md](./docs/formula-function-unsupported/README.md)
- Existing conformity harness: [src/engine/formula/__tests__/conformity-audit/harness.ts](./src/engine/formula/__tests__/conformity-audit/harness.ts)
- Coverage gate: [src/engine/formula/__tests__/conformity-audit/coverage-gate.test.ts](./src/engine/formula/__tests__/conformity-audit/coverage-gate.test.ts)
- Function registry: [src/engine/formula/functions.ts](./src/engine/formula/functions.ts)

## Goals

- Add the highest-value remaining **headless-feasible Excel functions** first.
- Keep each batch small enough to fit one agent context window.
- Make every batch independently reviewable and testable.
- Reuse shared numerical, date, and coupon-schedule helpers instead of duplicating math.
- Preserve the current Excel-style spill platform and lifting policy instead of reopening broad array semantics.

## Non-Goals

- Host-, UI-, or network-coupled functions in this wave: `RTD`, `STOCKHISTORY`, `GETPIVOTDATA`, `INFO`, `CELL`, `WEBSERVICE`, `TRANSLATE`, import/web functions, and similar live-service surfaces.
- Google-only or Google-first surfaces for this Excel-first wave: `ARRAYFORMULA`, `SORTN`, `JOIN`, `SPLIT`, `ISDATE`, `ISEMAIL`, `AVERAGE.WEIGHTED`, `MARGINOFERROR`, `TO_*`.
- Legacy byte-count / DBCS compatibility surface: `LEFTB`, `RIGHTB`, `MIDB`, `LENB`, `FINDB`, `SEARCHB`, `REPLACEB`, `ASC`, `DBCS`, `PHONETIC`.
- `SUBTOTAL` / `AGGREGATE` row-visibility semantics.
- Advanced non-scalar broadcasting or generic nested-array composition for selector/control arguments.
- `IMLOG`, which the evidence set already flags as not being a real Excel function.

## Delivery Contract For Every Batch

Every batch is only "done" when all of the following are true:

1. Deterministic conformity cases are added first in `src/engine/formula/__tests__/conformity-audit/`.
2. A dedicated batch doc is added under `docs/formula-function-conformity-audit/`.
3. The batch gets a dedicated test file under `src/engine/formula/__tests__/conformity-audit/function-groups/`.
4. `coverage-gate.test.ts` is updated so doc/test drift fails fast.
5. The engine implementation lands in the appropriate formula group and is registered in `functions.ts`.
6. Narrow conformity tests pass for the new batch, plus directly related headless engine tests.
7. The gap report is updated only if scope/priorities changed materially.

## Cross-Cutting Acceptance Criteria

### Conformity policy

- Default target is Excel semantics.
- Use Microsoft Support docs as primary sources; use Google docs only when a function is explicitly out of Excel scope or the Excel doc is missing.
- Prefer wrapper/alias implementations for legacy names when a modern equivalent exists, but only after confirming parameter mapping and tail/flag semantics.

### Spill and lifting policy

- New scalar functions should follow the current lifting policy of their neighboring family.
- If a function is a pure cell-wise scalar transform and the surrounding family already lifts, use the shared lifting helpers rather than inventing a custom broadcast path.
- If docs are silent or the function has selector/control arguments that would require nested arrays, keep the function scalar for v1.
- Array-native functions must spill from the anchor cell, preserve per-cell errors, return `#SPILL!` for blocked targets, and return `#CALC!` only where the documented contract calls for an empty dynamic-array result.
- Do **not** broaden generic broadcasting for already-array-returning or reference-returning helpers as part of this plan.

### Numerical stability

- Centralize reusable numerical helpers once, then reuse them across later batches.
- If a batch needs incomplete beta/gamma functions, inverse CDF solvers, or shared Newton/bisection logic, put that math in a shared helper instead of per-function copies.
- Iterative functions must use the iteration caps and tolerances already captured in the unsupported evidence set.

### Test depth

Each function should have happy-path coverage plus edge/error coverage. At minimum, each batch should cover:

- nominal example(s) from vendor docs
- boundary-domain failures (`#NUM!`, `#VALUE!`, `#N/A`, `#DIV/0!`) where documented
- omitted/default argument behavior
- legacy-wrapper behavior where a legacy name delegates to a modern equivalent
- spill behavior for any array-returning output

## Recommended Batch Order

This is the recommended first-wave order. It is deliberately front-loaded with easier wins and helper-building batches.

| Order | Batch | Primary Scope | Approx Size | Depends On |
| --- | --- | --- | --- | --- |
| 1 | `batch-32-financial-discount-treasury` | simple securities / discount / T-bill formulas | small | none |
| 2 | `batch-33-statistics-easy` | simple statistical follow-ons + one spill function | small | none |
| 3 | `batch-34-financial-iterative-cashflow` | solver-based TVM / IRR family | medium | none |
| 4 | `batch-35-statistics-beta-gamma` | beta/gamma distributions + legacy wrappers | medium | `batch-33` |
| 5 | `batch-36-financial-coupon-schedule-duration` | coupon calendar primitives + duration | medium | `batch-32` |
| 6 | `batch-37-statistics-chi-f` | chi-square / F families + wrappers | medium | `batch-35` |
| 7 | `batch-38-statistics-t-lognorm-discrete` | T/lognormal/discrete families + wrappers | medium-large | `batch-35`, `batch-37` |
| 8 | `batch-39-financial-pricing-accrual-odd-coupon` | pricing / yield / accrual / odd-coupon / French amortization | large | `batch-36` required |

## Parallelization Model

Use three lanes:

- Lane A, finance-core: batches 32 -> 36 -> 39
- Lane B, finance-iterative: batch 34
- Lane C, statistics: batches 33 -> 35 -> 37 -> 38

Safe first-wave parallel start:

- one agent on batch 32
- one agent on batch 33
- one agent on batch 34

Do **not** start batches 35, 37, and 38 in parallel with each other until the shared numerical-helper surface is stable.

Do **not** start batch 39 until the coupon schedule/date-basis helpers from batch 36 are settled.

## Batch Specs

### Batch 32: Financial Discount / Treasury

- Proposed doc: `docs/formula-function-conformity-audit/batch-32-financial-discount-treasury.md`
- Proposed test: `src/engine/formula/__tests__/conformity-audit/function-groups/financial-discount-treasury.test.ts`
- Likely code paths:
  - `src/engine/formula/function-groups/financial.ts`
  - shared date/basis helpers in the same file or a new shared financial helper
- Functions:
  - `DISC`
  - `INTRATE`
  - `RECEIVED`
  - `PRICEDISC`
  - `TBILLEQ`
  - `TBILLPRICE`
  - `TBILLYIELD`
  - `YIELDDISC`
- Primary evidence:
  - `docs/formula-function-unsupported/fin-3-securities-bonds.md`
- Why first:
  - high user value
  - deterministic
  - mostly scalar formulas over dates + basis
  - does not require coupon schedule generation
- Success criteria:
  - shared `[basis]` validation matches Excel docs
  - settlement/maturity ordering errors are correct
  - Treasury bill day-count limits are respected
  - exact vendor examples or documented approximations match within tight tolerance
  - no spill-specific behavior beyond existing scalar-lifting policy
- Key edge cases:
  - invalid basis -> `#NUM!`
  - settlement >= maturity -> `#NUM!`
  - malformed dates / non-numeric args -> `#VALUE!`

### Batch 33: Statistics Easy

- Proposed doc: `docs/formula-function-conformity-audit/batch-33-statistics-easy.md`
- Proposed test: `src/engine/formula/__tests__/conformity-audit/function-groups/statistics-easy.test.ts`
- Likely code paths:
  - `src/engine/formula/function-groups/statistics-descriptive.ts`
  - `src/engine/formula/function-groups/statistics-regression.ts`
  - `src/engine/formula/function-groups/statistics-distributions-core.ts`
- Functions:
  - `FISHER`
  - `FISHERINV`
  - `MODE.MULT`
  - `CONFIDENCE`
  - `CONFIDENCE.NORM`
  - `Z.TEST`
  - `ZTEST`
- Primary evidence:
  - `docs/formula-function-unsupported/stat-1-descriptives-rank.md`
  - `docs/formula-function-unsupported/stat-2-distributions-a.md`
  - `docs/formula-function-unsupported/stat-3-distributions-b.md`
  - `docs/formula-function-unsupported/stat-4-regression-forecast-variance.md`
- Why early:
  - low infrastructure cost
  - good confidence-building batch
  - introduces one clean spill case (`MODE.MULT`)
- Success criteria:
  - `MODE.MULT` spills vertically from the anchor and returns `#N/A` when no duplicates exist
  - `CONFIDENCE` is implemented as Excel's legacy alias contract, not a guess
  - `ZTEST` matches `Z.TEST` semantics and default tail/significance behavior
  - scalar numeric-domain errors match Excel docs
- Key edge cases:
  - `FISHER` domain limits around `x <= -1` or `x >= 1`
  - `FISHERINV(FISHER(x))` round-trip sanity checks
  - `MODE.MULT` tie ordering and spill shape

### Batch 34: Financial Iterative Cashflow

- Proposed doc: `docs/formula-function-conformity-audit/batch-34-financial-iterative-cashflow.md`
- Proposed test: `src/engine/formula/__tests__/conformity-audit/function-groups/financial-iterative-cashflow.test.ts`
- Likely code paths:
  - `src/engine/formula/function-groups/financial.ts`
  - `src/engine/formula/function-groups/financial-tvm-follow-ons.ts`
  - shared root-finding helper if one does not already exist
- Functions:
  - `RATE`
  - `IRR`
  - `MIRR`
  - `XNPV`
  - `XIRR`
  - `CUMIPMT`
  - `CUMPRINC`
- Primary evidence:
  - `docs/formula-function-unsupported/fin-1-tvm-cashflow.md`
- Success criteria:
  - iteration caps and tolerances match the documented contracts
  - `IRR` / `XIRR` reject all-positive or all-negative cashflow sets with the documented error
  - `XNPV` / `XIRR` honor the Excel 365-day basis
  - cumulative functions honor `type` and period ordering rules
  - sign conventions align with the already-shipped TVM family
- Key edge cases:
  - non-convergence -> `#NUM!`
  - first cashflow date ordering and duplicate dates
  - `type` outside `{0,1}` -> `#NUM!`

### Batch 35: Statistics Beta / Gamma

- Proposed doc: `docs/formula-function-conformity-audit/batch-35-statistics-beta-gamma.md`
- Proposed test: `src/engine/formula/__tests__/conformity-audit/function-groups/statistics-beta-gamma.test.ts`
- Likely code paths:
  - `src/engine/formula/function-groups/statistics-distributions-core.ts`
  - a new shared numerical helper for beta/gamma special functions if needed
- Functions:
  - `BETA.DIST`
  - `BETA.INV`
  - `BETADIST`
  - `BETAINV`
  - `GAMMA`
  - `GAMMA.DIST`
  - `GAMMA.INV`
  - `GAMMADIST`
  - `GAMMAINV`
- Primary evidence:
  - `docs/formula-function-unsupported/stat-2-distributions-a.md`
- Success criteria:
  - modern functions land first, legacy names wrap them with Excel-correct parameter mapping
  - cumulative vs density mode is correct for every `*.DIST`
  - inverse functions use stable solvers and documented failure contracts
  - gamma special-function helpers are shared, not duplicated
- Key edge cases:
  - shape/scale arguments <= 0 -> `#NUM!`
  - probability outside valid interval -> `#NUM!`
  - legacy wrappers preserve Excel defaults instead of blindly mirroring modern signatures

### Batch 36: Financial Coupon Schedule / Duration

- Proposed doc: `docs/formula-function-conformity-audit/batch-36-financial-coupon-schedule-duration.md`
- Proposed test: `src/engine/formula/__tests__/conformity-audit/function-groups/financial-coupon-schedule-duration.test.ts`
- Likely code paths:
  - `src/engine/formula/function-groups/financial.ts`
  - shared coupon schedule and day-count helpers
- Functions:
  - `COUPDAYBS`
  - `COUPDAYS`
  - `COUPDAYSNC`
  - `COUPNCD`
  - `COUPNUM`
  - `COUPPCD`
  - `DURATION`
  - `MDURATION`
- Primary evidence:
  - `docs/formula-function-unsupported/fin-3-securities-bonds.md`
- Success criteria:
  - one shared coupon-calendar helper drives all `COUP*` functions
  - settlement/frequency/basis validation matches Excel
  - `DURATION` / `MDURATION` reuse the same schedule primitives instead of reimplementing them
  - this batch creates the reusable foundation required by batch 39
- Key edge cases:
  - invalid frequency or basis -> `#NUM!`
  - settlement >= maturity -> `#NUM!`
  - coupon roll behavior around month-end

### Batch 37: Statistics Chi / F

- Proposed doc: `docs/formula-function-conformity-audit/batch-37-statistics-chi-f.md`
- Proposed test: `src/engine/formula/__tests__/conformity-audit/function-groups/statistics-chi-f.test.ts`
- Likely code paths:
  - `src/engine/formula/function-groups/statistics-distributions-core.ts`
  - shared numerical helpers introduced in batch 35
- Functions:
  - `CHISQ.DIST`
  - `CHISQ.DIST.RT`
  - `CHISQ.INV`
  - `CHISQ.INV.RT`
  - `CHISQ.TEST`
  - `CHIDIST`
  - `CHIINV`
  - `CHITEST`
  - `F.DIST`
  - `F.DIST.RT`
  - `F.INV`
  - `F.INV.RT`
  - `F.TEST`
  - `FDIST`
  - `FINV`
  - `FTEST`
- Primary evidence:
  - `docs/formula-function-unsupported/stat-2-distributions-a.md`
- Success criteria:
  - right-tail vs left-tail semantics are explicit and tested
  - legacy wrappers (`CHIDIST`, `CHIINV`, `CHITEST`, `FDIST`, `FINV`, `FTEST`) delegate to the canonical implementations with verified argument mapping
  - matrix/range input validation for `CHISQ.TEST` and `F.TEST` matches Excel
- Key edge cases:
  - invalid degrees of freedom -> `#NUM!`
  - mismatched array dimensions in test functions -> `#N/A` or `#VALUE!` per docs
  - inverse functions return documented errors on out-of-domain probabilities

### Batch 38: Statistics T / Lognormal / Discrete

- Proposed doc: `docs/formula-function-conformity-audit/batch-38-statistics-t-lognorm-discrete.md`
- Proposed test: `src/engine/formula/__tests__/conformity-audit/function-groups/statistics-t-lognorm-discrete.test.ts`
- Likely code paths:
  - `src/engine/formula/function-groups/statistics-distributions-core.ts`
  - shared numerical helpers from batches 35 and 37
- Functions:
  - `T.DIST`
  - `T.DIST.2T`
  - `T.DIST.RT`
  - `T.INV`
  - `T.INV.2T`
  - `T.TEST`
  - `TDIST`
  - `TINV`
  - `TTEST`
  - `LOGNORM.DIST`
  - `LOGNORM.INV`
  - `LOGINV`
  - `LOGNORMDIST`
  - `HYPGEOM.DIST`
  - `HYPGEOMDIST`
  - `NEGBINOM.DIST`
  - `NEGBINOMDIST`
  - `WEIBULL.DIST`
  - `WEIBULL`
  - `PROB`
- Primary evidence:
  - `docs/formula-function-unsupported/stat-3-distributions-b.md`
  - `docs/formula-function-unsupported/stat-4-regression-forecast-variance.md`
- Success criteria:
  - modern T-family functions ship before legacy wrappers
  - one-sided vs two-sided semantics are explicit and tested
  - discrete functions respect integer-domain validation and cumulative flags
  - `PROB` handles inclusive lower/upper bounds correctly
- Key edge cases:
  - non-integer count parameters
  - invalid probability domain
  - `T.TEST` tails/type validation
  - `WEIBULL` legacy wrapper mode mapping

### Batch 39: Financial Pricing / Accrual / Odd Coupon

- Proposed doc: `docs/formula-function-conformity-audit/batch-39-financial-pricing-accrual-odd-coupon.md`
- Proposed test: `src/engine/formula/__tests__/conformity-audit/function-groups/financial-pricing-accrual-odd-coupon.test.ts`
- Likely code paths:
  - `src/engine/formula/function-groups/financial.ts`
  - `src/engine/formula/function-groups/financial-depreciation.ts`
  - coupon helpers from batch 36
- Functions:
  - `ACCRINT`
  - `ACCRINTM`
  - `AMORDEGRC`
  - `AMORLINC`
  - `PRICE`
  - `PRICEMAT`
  - `YIELD`
  - `YIELDMAT`
  - `ODDFPRICE`
  - `ODDFYIELD`
  - `ODDLPRICE`
  - `ODDLYIELD`
- Primary evidence:
  - `docs/formula-function-unsupported/fin-2-depreciation.md`
  - `docs/formula-function-unsupported/fin-3-securities-bonds.md`
- Success criteria:
  - pricing/yield functions reuse the coupon schedule foundation from batch 36
  - odd first/last coupon date-order constraints are explicit and tested
  - accrual functions match Excel basis handling and issue/settlement ordering
  - `AMORDEGRC` / `AMORLINC` use shared depreciation/date helpers rather than bespoke logic
- Key edge cases:
  - invalid issue/first_coupon/settlement/maturity ordering
  - invalid basis / frequency
  - near-zero yields and negative-price-invalid cases
- Size note:
  - if this batch proves too large after the first harness pass, split it into:
    - `39a`: `ACCRINT`, `ACCRINTM`, `PRICE`, `PRICEMAT`, `YIELD`, `YIELDMAT`
    - `39b`: `ODDFPRICE`, `ODDFYIELD`, `ODDLPRICE`, `ODDLYIELD`, `AMORDEGRC`, `AMORLINC`

## Explicitly Deferred After This Wave

Re-baseline after batch 39 before planning these:

- lookup/reference functions that need new reference semantics or product decisions: `AREAS`, `GROUPBY`, `PIVOTBY`
- info/workbook functions that need runtime metadata: `SHEETS`, `ISOMITTED`
- host/live-service surfaces: `RTD`, `GETPIVOTDATA`, `CELL`, `INFO`, `STOCKHISTORY`
- Google-first text/array functions: `JOIN`, `SPLIT`, `ARRAYFORMULA`, `SORTN`
- remaining excluded web/import/display-only families

## Handoff Notes For The Next Agent

- Do not treat `docs/formula-function-unsupported/` as a second roadmap; it is source evidence.
- Prefer dedicated new batch docs/tests over overloading the earlier broad test files.
- Keep batch commits narrow. One batch per PR is ideal.
- If numerical helpers become shared infrastructure, land them in the earliest dependent batch and have later batches consume them.
- After each batch, update the normalized missing-count snapshot only if the batch is actually complete.
