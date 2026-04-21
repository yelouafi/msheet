# Excel Function Expansion PRD

Generated: 2026-04-21

## Purpose

This document turns `FORMULA_GAP_REPORT.md` into a handoff-ready implementation plan for adding more Excel-compatible worksheet functions to the headless engine.

The plan is intentionally optimized for another AI coding assistant:

- keep the number of primary tasks low
- keep each batch small enough for one agent context window
- keep batches parallel-safe by minimizing shared write scopes
- require deterministic, conformity-style tests before a batch is considered done
- prefer easy wins and reusable foundations first

## Source Of Truth

Use the current codebase as the final truth source when it disagrees with older planning docs.

- Planning input: `FORMULA_GAP_REPORT.md`
- Vendor-contract input: `docs/formula-function-unsupported/`
- Current implementation input: `src/engine/formula/functions.ts` plus `src/engine/formula/function-groups/`
- Current safety net: `src/engine/formula/__tests__/conformity-audit/` and `src/engine/__tests__/`

Important reconciliation note:

- The gap report is stale in a few places. Do not reschedule work that is already live in code.
- Verified examples already implemented despite older docs/report rows: `LOOKUP`, `FORMULATEXT`, `ARRAY_CONSTRAIN`, `FLATTEN`, `FREQUENCY`, `SUMX2MY2`, `SUMX2PY2`, `SUMXMY2`, `CONVERT`, `MMULT`, `MDETERM`, `MINVERSE`, `COMPLEX`, `IMABS`, `IMAGINARY`, `IMARGUMENT`, `IMCONJUGATE`, `IMREAL`, `IMSUM`, `IMSUB`, `TEXT`, `DOLLAR`, `FIXED`, `NUMBERVALUE`, `TEXTJOIN`, `TEXTBEFORE`, `TEXTAFTER`, `TEXTSPLIT`, `UNICHAR`, `UNICODE`, `VALUETOTEXT`, `RANDARRAY`, `EXPAND`, `TRIMRANGE`, `PERCENTOF`, and `MUNIT`.
- Before starting any batch, the implementing agent should confirm the target functions are still absent from `src/engine/formula/function-groups/`.

## Goals

- Add a meaningful wave of missing Excel functions without reopening spill-platform design.
- Keep all work headless-engine first.
- Make every shipped function auditable against vendor behavior, not just "works for one example".
- Reuse existing lifting, spill, coercion, and conformity-harness infrastructure instead of inventing parallel systems.

## Non-Goals

- No UI-only or rendering-only formula semantics.
- No host-coupled metadata/service functions in this wave.
- No network/import functions in this wave.
- No attempt to solve advanced nested-array broadcasting in this wave.
- No attempt to make the stale gap report perfectly current before implementation begins; update it after each shipped batch.

## Global Requirements

Every batch must satisfy all of the following:

- Engine-first: implementation lives in `src/engine/formula/` and must stay free of DOM/React/Zustand concerns.
- Test-first: add or tighten conformity tests before treating implementation as done.
- Excel-first semantics: when Excel and Google Sheets differ, prefer Excel for this wave unless the batch explicitly says otherwise.
- Batch isolation: one batch should have one primary implementation owner and a clearly defined write scope.
- Documentation parity: every new batch needs a matching conformity doc and a matching audit test file.
- Gap-report hygiene: after a batch lands, update the relevant rows in `FORMULA_GAP_REPORT.md`.

Every batch should follow this sequence:

1. Add the new conformity-audit batch doc.
2. Add the matching audit-harness tests.
3. Implement the engine changes.
4. Add engine/runtime regression tests when spill, reference, or recalc semantics are involved.
5. Update `coverage-gate.test.ts`.
6. Update `FORMULA_GAP_REPORT.md`.

## Array And Spill Policy

New work must preserve the current array model instead of redefining it.

- Scalar results stay in the anchor cell.
- Multi-cell array/reference results spill from the anchor cell.
- A blocked spill footprint must return `#SPILL!` at the anchor.
- A 1x1 array-like result should still collapse to a scalar at the anchor.
- Spill children must remain anchor-owned and must be cleared/reprojected on recalc.
- Per-cell errors inside spilled arrays must be preserved; do not collapse an entire array to one anchor-level error unless Excel does.
- Shared scalar lifting should keep the existing rule: scalar broadcast is allowed, same-shape non-scalars are allowed, mismatched non-scalar shapes return `#VALUE!`.
- Advanced non-scalar broadcasting remains out of scope.
- Already-array-returning or reference-returning helpers must not silently opt into generic lifting unless the batch explicitly defines the shape contract.

Every spill-aware batch must include:

- one happy-path spill shape assertion
- one blocked-footprint `#SPILL!` assertion
- one recalc or resize assertion proving stale spill children are replaced
- one downstream-consumer test proving the spilled/reference result composes with the rest of the engine

## Conformity Testing Standard

For each function, aim for at least:

- 1 happy-path case
- 1 default-argument or coercion case
- 1 documented error-contract case
- 1 array/lifting/spill case when the function is expected to lift or spill

For alias families, add at least one parity case that proves the alias behaves like the canonical function when vendor docs say they are drop-in equivalents.

Use:

- `src/engine/formula/__tests__/conformity-audit/function-groups/*.test.ts` for vendor-contract cases
- `src/engine/__tests__/engine.test.ts` and `src/engine/formula/__tests__/runtime/*.test.ts` for spill/recalc/runtime behavior
- `coverage-gate.test.ts` so docs and tests cannot drift

## Parallelization Rules

- Do not split two agents into the same hot implementation file unless that is the explicit plan.
- Prefer new function-group modules for new families instead of growing `math.ts`, `lookup.ts`, or `aggregates.ts` even further.
- Treat `src/engine/formula/functions.ts` and `coverage-gate.test.ts` as shared integration files; either reserve them for a final integrator pass or rebase carefully.

## Primary Batches

These are the recommended primary batches for this wave. They are ordered by expected ROI and implementation risk, with easy wins first.

### Batch 1: Engineering Complex Expansion

- Priority: P1
- Why now: the parser/formatter/core complex helpers already exist, so this is the highest-leverage missing Excel family with the least new infrastructure.
- Functions:
  `IMCOS`, `IMCOSH`, `IMCOT`, `IMCOTH`, `IMCSC`, `IMCSCH`, `IMDIV`, `IMEXP`, `IMLN`, `IMLOG10`, `IMLOG2`, `IMPOWER`, `IMPRODUCT`, `IMSEC`, `IMSECH`, `IMSIN`, `IMSINH`, `IMSQRT`, `IMTAN`, `IMTANH`
- Primary write scope:
  - `src/engine/formula/function-groups/engineering-complex-core.ts`
  - `src/engine/formula/functions.ts`
  - `src/engine/formula/__tests__/conformity-audit/function-groups/engineering-complex-advanced.test.ts`
  - `docs/formula-function-conformity-audit/batch-26-engineering-complex-advanced.md`
  - `src/engine/formula/__tests__/conformity-audit/coverage-gate.test.ts`
- Success criteria:
  - all functions register as first-class functions
  - existing complex parse/format helpers are reused instead of duplicated
  - unary, binary, and text-returning complex functions all match Excel-style contracts closely enough for deterministic audit coverage
  - at least one unary and one binary complex function prove element-wise lifting over same-shape array inputs
- Required edge cases:
  - lowercase `i` / `j` suffix handling
  - mixed suffix-family rejection
  - invalid complex literals
  - divide-by-zero and singular/pole behavior where applicable
  - principal-value behavior for `IMLN`, `IMPOWER`, and `IMSQRT`
  - branch-cut tolerance via approximate assertions

### Batch 2: Engineering Bessel Functions

- Priority: P1
- Why now: small pure-numeric family, good Excel coverage win, limited write scope.
- Functions:
  `BESSELI`, `BESSELJ`, `BESSELK`, `BESSELY`
- Primary write scope:
  - `src/engine/formula/function-groups/engineering-bessel.ts`
  - `src/engine/formula/functions.ts`
  - `src/engine/formula/__tests__/conformity-audit/function-groups/engineering-bessel.test.ts`
  - `docs/formula-function-conformity-audit/batch-27-engineering-bessel.md`
  - `src/engine/formula/__tests__/conformity-audit/coverage-gate.test.ts`
- Success criteria:
  - all four functions are present with deterministic approximation-based tests
  - numeric-domain errors match Excel contracts as closely as practical
  - functions use shared scalar/vectorized helpers so array inputs lift consistently with the rest of the engine
- Required edge cases:
  - order coercion/truncation rules
  - invalid numeric domains, especially for `BESSELK` and `BESSELY`
  - approximate-value assertions with explicit tolerances
  - array-lift behavior over scalar plus range inputs

### Batch 3: Modern Text Regex Surface

- Priority: P2
- Why now: high user-facing value, one main source file, still inside the headless engine.
- Functions:
  `REGEXEXTRACT`, `REGEXREPLACE`, `REGEXTEST`, `BAHTTEXT`
- Optional compatibility extension after the Excel-first path is stable:
  `REGEXMATCH`
- Primary write scope:
  - `src/engine/formula/function-groups/text.ts`
  - `src/engine/formula/__tests__/conformity-audit/function-groups/text-regex.test.ts`
  - `docs/formula-function-conformity-audit/batch-28-text-regex.md`
  - `src/engine/formula/__tests__/conformity-audit/coverage-gate.test.ts`
- Success criteria:
  - Excel regex functions exist with a documented regex-engine choice
  - unsupported flavor differences are documented explicitly instead of silently diverging
  - text functions integrate cleanly with current scalar-lifting behavior
- Required edge cases:
  - no-match behavior
  - capture-group behavior
  - replacement backreferences
  - invalid pattern handling
  - Unicode/text coercion behavior
  - `BAHTTEXT` numeric domain and textual formatting expectations
- Important note:
  - the batch owner must make the regex-engine decision explicit in the doc; do not leave flavor choice implicit

### Batch 4: Database Criteria Functions

- Priority: P2
- Why now: a whole Excel family can land off one shared criteria evaluator.
- Functions:
  `DAVERAGE`, `DCOUNT`, `DCOUNTA`, `DGET`, `DMAX`, `DMIN`, `DPRODUCT`, `DSTDEV`, `DSTDEVP`, `DSUM`, `DVAR`, `DVARP`
- Primary write scope:
  - `src/engine/formula/function-groups/database.ts`
  - `src/engine/formula/functions.ts`
  - `src/engine/formula/__tests__/conformity-audit/function-groups/database.test.ts`
  - `docs/formula-function-conformity-audit/batch-29-database.md`
  - `src/engine/formula/__tests__/conformity-audit/coverage-gate.test.ts`
- Success criteria:
  - one shared criteria-range evaluator powers the full family
  - field lookup works by label and by positional index when Excel allows it
  - `DGET` correctly distinguishes zero-match vs multi-match cases
  - the batch uses a shared deterministic sample database fixture
- Required edge cases:
  - AND across criteria columns, OR across criteria rows
  - numeric vs text matching
  - blank criteria and blank database cells
  - invalid field specifiers
  - no-match behavior and `DGET` ambiguity behavior

### Batch 5: Regression And Forecast Arrays

- Priority: P2
- Why now: current matrix and spill foundations make this family much more tractable than it used to be.
- Functions:
  `FORECAST`, `FORECAST.LINEAR`, `LINEST`, `LOGEST`, `TREND`, `GROWTH`
- Explicitly not in this batch:
  `FORECAST.ETS`, `FORECAST.ETS.CONFINT`, `FORECAST.ETS.SEASONALITY`, `FORECAST.ETS.STAT`
- Primary write scope:
  - `src/engine/formula/function-groups/statistics-trend.ts`
  - `src/engine/formula/functions.ts`
  - `src/engine/formula/__tests__/conformity-audit/function-groups/statistics-trend.test.ts`
  - `docs/formula-function-conformity-audit/batch-30-statistics-trend.md`
  - `src/engine/formula/__tests__/conformity-audit/coverage-gate.test.ts`
  - `src/engine/__tests__/engine.test.ts`
- Success criteria:
  - scalar forecast functions return correct values for canonical Excel examples
  - `LINEST`, `LOGEST`, `TREND`, and `GROWTH` spill with correct output shapes
  - `INDEX`/consumer formulas can read spilled regression results
  - known-x/known-y validation matches Excel contracts closely
- Required edge cases:
  - omitted `known_x` defaults
  - `const` and `stats` flags on `LINEST` / `LOGEST`
  - shape mismatch between known arrays
  - blocked spill footprints
  - exact spill dimensions for multi-row diagnostics

### Batch 6: Core Statistical Distributions

- Priority: P3
- Why now: this batch gives broad Excel parity gains while staying mostly within closed-form or well-bounded inverse computations.
- Functions:
  `BINOM.DIST`, `BINOM.DIST.RANGE`, `BINOM.INV`, `BINOMDIST`, `CRITBINOM`, `EXPON.DIST`, `EXPONDIST`, `GAUSS`, `NORM.DIST`, `NORM.INV`, `NORM.S.DIST`, `NORM.S.INV`, `NORMDIST`, `NORMINV`, `NORMSDIST`, `NORMSINV`, `PHI`, `POISSON`, `POISSON.DIST`
- Primary write scope:
  - `src/engine/formula/function-groups/statistics-distributions-core.ts`
  - `src/engine/formula/functions.ts`
  - `src/engine/formula/__tests__/conformity-audit/function-groups/statistics-distributions-core.test.ts`
  - `docs/formula-function-conformity-audit/batch-31-statistics-distributions-core.md`
  - `src/engine/formula/__tests__/conformity-audit/coverage-gate.test.ts`
- Success criteria:
  - canonical and legacy alias names are both supported where appropriate
  - non-drop-in aliases remain distinct when vendor docs require different signatures
  - inverse/distribution numerical methods are deterministic enough for stable audit tolerances
  - scalar numeric functions use the shared vectorization path where appropriate
- Required edge cases:
  - probability-domain validation
  - cumulative-flag semantics
  - inverse-iteration failure behavior where documented
  - alias equivalence cases
  - array-lift behavior for at least one representative function from each family

## Deferred Lanes

These should stay out of the primary wave unless the user explicitly reprioritizes them.

### Deferred: Advanced Statistical Distributions And Statistical Tests

- Families:
  `BETA*`, `GAMMA*`, `LOGNORM*`, `WEIBULL*`, `HYPGEOM*`, `NEGBINOM*`, `CHISQ*`, `F.*`, `T.*`, `CONFIDENCE*`, `PROB`, `Z.TEST`, `ZTEST`, `F.TEST`, `FTEST`, `T.TEST`, `TTEST`
- Why deferred:
  - heavier numerical methods
  - more iteration/tail-direction traps
  - larger doc/test surface than a single clean first-wave batch

### Deferred: Financial Cashflow, Rate Iteration, And Securities

- Families:
  `IRR`, `MIRR`, `XIRR`, `NPV`, `XNPV`, `RATE`, `CUMIPMT`, `CUMPRINC`, `TBILL*`, `PRICE`, `YIELD`, `DISC`, `INTRATE`, `RECEIVED`, `PRICEDISC`, `PRICEMAT`, `YIELDDISC`, `YIELDMAT`, `ACCRINT*`, `COUP*`, `DURATION`, `MDURATION`, `ODDF*`, `ODDL*`
- Why deferred:
  - shared basis/date-order constraints
  - iterative solvers
  - larger risk of subtle Excel-contract drift

### Deferred: Lookup/Info/Metadata Functions That Need New Engine Capabilities

- Functions:
  `AREAS`, `CELL`, `INFO`, `SHEETS`, `GETPIVOTDATA`, `GROUPBY`, `PIVOTBY`, `RTD`, `STOCKHISTORY`, `ISOMITTED`, `INDIRECT(..., FALSE)` parity cleanup
- Why deferred:
  - union references, workbook metadata, host services, or omitted-argument plumbing are separate engine decisions

### Deferred: Web/Import/Network And Google-Only Utility Surface

- Functions:
  `AI`, `DETECTLANGUAGE`, `ENCODEURL`, `FILTERXML`, `GOOGLEFINANCE`, `GOOGLETRANSLATE`, `HYPERLINK`, `IMAGE`, `IMPORT*`, `ISURL`, `QUERY`, `SPARKLINE`, `WEBSERVICE`, plus Google-only utility functions such as `ARRAYFORMULA`
- Why deferred:
  - host/network coupling or non-Excel scope

### Deferred: View-Metadata Aggregate Semantics

- Functions:
  `SUBTOTAL`, `AGGREGATE`
- Why deferred:
  - correct hidden-row, filtered-row, and nested-aggregate behavior needs worksheet-view metadata in the evaluation context

## Batch Acceptance Checklist

A batch is not done until all of these are true:

- all listed functions resolve through the registry
- the conformity batch doc exists
- the conformity test file exists and covers every function in the doc
- `coverage-gate.test.ts` knows about the new doc/test pair
- targeted headless tests are green
- spill behavior is covered when relevant
- `FORMULA_GAP_REPORT.md` is updated to reflect the shipped state

## Recommended Execution Order

If only one agent is working:

1. Batch 1
2. Batch 2
3. Batch 3
4. Batch 4
5. Batch 5
6. Batch 6

If multiple agents are working in parallel:

- Lane A: Batch 1
- Lane B: Batch 2
- Lane C: Batch 3
- Lane D: Batch 4
- Start Batch 5 only after the first four are stable enough to avoid shared integration churn
- Batch 6 should start after Batch 5 establishes the preferred distribution-helper patterns

