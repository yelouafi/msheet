# PRD: Next-Wave Excel Function Expansion

## Status

- Historical easy-win batches `13-18` are already implemented.
- This document supersedes the old `PRD.md` as the handoff plan for the next wave only.
- Canonical product/backlog status still lives in `FORMULA_GAP_REPORT.md`.
- The goal here is execution planning: a small number of single-agent-sized batches that can be handed to another coding assistant with minimal ambiguity.
- Because the receiving model can parallelize aggressively, the preferred execution shape is now one broad first wave of focused tracks totaling about `30` functions, not a tiny starter batch.

## Goals

- Add more high-value Excel-compatible functions without reopening the spill platform design.
- Keep the work parallelizable across subagents with low merge pain.
- Make every batch test-first, deterministic, and conformity-driven.
- Prefer easy wins first: closed-form math, table-driven behavior, or functions that reuse already-shipped helpers.

## Non-Goals For This Wave

- Host-coupled or external-service functions: `RTD`, `GETPIVOTDATA`, `STOCKHISTORY`, `INFO`, `CELL`, `SHEETS`, `WEBSERVICE`, `IMPORT*`, `GOOGLEFINANCE`, `QUERY`, `SPARKLINE`.
- Large new spill surfaces that imply fresh composition policy: `GROUPBY`, `PIVOTBY`, `ARRAYFORMULA`, `SORTN`.
- Regex-family work until there is an explicit engine decision on regex flavor.
- Legacy DBCS / byte-count compatibility functions.
- Iterative financial solvers and heavy date/basis finance in this wave: `RATE`, `IRR`, `XIRR`, `XNPV`, bond/securities families.
- Cross-cutting generic lifting for already-array-returning or reference-returning helpers beyond the current policy.

## Hard Constraints

- Keep engine logic self-contained under `src/engine/`.
- Every behavior change must land with headless tests.
- Formula parity tests should start in `src/engine/formula/__tests__/conformity-audit/function-groups/`.
- Spill-native or spill-sensitive work must also add direct engine tests in `src/engine/__tests__/engine.test.ts`.
- Use Microsoft docs as the primary contract unless the function is explicitly Google-only.
- Do not weaken existing engine tests to make new work pass.

## Parallelization Model

### Batch sizing rule

Each batch should fit in a single agent context window without requiring broad rereads of unrelated files. The preferred pattern is:

- one new function-group file per batch
- one new conformity audit file per batch
- one new conformity evidence doc per batch

### Integration-owner rule

Keep these shared files owned by one final integration pass:

- `src/engine/formula/functions.ts`
- `src/engine/formula/__tests__/conformity-audit/coverage-gate.test.ts`
- `FORMULA_GAP_REPORT.md`

### Recommended max parallelism

- Maximum concurrent implementation batches: `8`
- Best first parallel wave: batches `19-25`, totaling `30` functions across `7` focused tracks
  - batch `19` lookup/formula-text
  - batch `20` financial TVM follow-ons
  - batch `21` array light spill/reducers
  - batch `22` `CONVERT`
  - batch `23` complex core
  - batch `24` matrix algebra
  - batch `25` depreciation core
- Best second wave:
  - batch `26` database criteria aggregates
- After that:
  - statistics, iterative finance, and remaining complex follow-ons after the first wave lands

Financial batches should not be run in parallel with other financial batches unless they are split into distinct files first.

## Shared Test Policy

Every batch is done only when all of the following are true:

1. A new conformity audit file exists under `src/engine/formula/__tests__/conformity-audit/function-groups/`.
2. A matching evidence doc exists under `docs/formula-function-conformity-audit/`.
3. Every new function is mentioned directly in the matching conformity file so the coverage gate can see it.
4. Happy path, argument-count validation, documented error contract, and at least one edge case are covered for every function.
5. Spill-native or spill-sensitive work has direct engine coverage in `src/engine/__tests__/engine.test.ts`.
6. The batch file passes in isolation before the full formula suites are run.

Explicit anti-reward-hacking rule:

- Do not modify, weaken, skip, delete, relocate, or narrow existing tests in order to make the suite pass.
- Do not change expected values unless the vendor contract, product decision, or source evidence was wrong, and if that happens the same change must also update the supporting docs and explain the reason.
- The implementation must move toward the tests and documented semantics; the tests are not disposable scaffolding.

Use these commands:

```sh
npx vitest run src/engine/formula/__tests__/conformity-audit/function-groups/<new-batch-test-file>
npm run test:formula:conformity
npm run test:formula
npm test
```

If a batch changes shared evaluator, parser, spill, or coercion helpers, also run the directly-related runtime tests.

## Shared Spill And Array Contract

The engine already has a real spill platform. New work should treat it as an existing contract, not as something to redesign.

### Current platform assumptions to preserve

- Multi-cell formula results spill from the anchor cell.
- Blocked targets and merged-range intersections return `#SPILL!`.
- Empty dynamic-array slices use `#CALC!` where the function contract calls for it.
- `1x1` array results collapse back to a plain scalar and should not leave spill metadata behind.
- Spill children resolve back to the anchor for edit/selection flows.
- Per-cell errors in lifted arrays should remain per-cell errors.

### Array-lifting policy to preserve

- Scalar broadcast over an array is allowed.
- Same-shape non-scalar inputs can lift element-wise.
- Mismatched non-scalar shapes should return `#VALUE!`.
- Do not expand generic lifting for already-array-returning or reference-returning helpers in this wave.

That explicit non-goal still applies to helpers such as:

- `XLOOKUP`
- `INDEX`
- `OFFSET`
- `SEQUENCE`
- `TAKE`
- `DROP`
- `SORT`
- `SORTBY`
- `UNIQUE`
- `TEXTSPLIT`
- `EXPAND`
- `TOCOL`
- `TOROW`
- `WRAPROWS`
- `WRAPCOLS`
- `MAKEARRAY`
- `MUNIT`
- `TRIMRANGE`

### Spill-specific edge cases every relevant batch must cover

- same-shape lift success
- scalar broadcast
- mismatched non-scalar `#VALUE!`
- anchor/child metadata
- blocker `#SPILL!`
- merged-range blocking when applicable
- spill resize shrink/cleanup
- downstream formulas that reference a spill child before the spill exists
- scalar fallback after a previous spill
- documented blank and error materialization rules

## Main Batch Plan

This plan is intentionally capped at `8` implementation batches.

Execution note:

- The intended handoff is not "do batch 19 and stop".
- The intended handoff is "treat batches `19-25` as the initial execution wave", because together they total `30` functions while still staying cleanly parallelizable by domain.
- Batch `26` is intentionally held one step later because it unlocks many functions but has more shared-criteria logic and a larger risk of helper churn.

### Batch 19: Lookup And Formula Text

Scope:

- `LOOKUP`
- `FORMULATEXT`

Why this batch first:

- Smallest high-confidence Excel-only batch.
- Reuses existing lookup search infrastructure and existing `getCellInput` support in the evaluator/harness.
- Good momentum batch for a new coding assistant.

Recommended write scope:

- `src/engine/formula/function-groups/lookup-extras.ts` (new)
- `src/engine/formula/functions.ts`
- `src/engine/formula/__tests__/conformity-audit/function-groups/lookup-formula-text.test.ts` (new)
- `docs/formula-function-conformity-audit/batch-19-lookup-formula-text.md` (new)

Success criteria:

- `LOOKUP` supports vector and array forms with Excel-style last-`<=` behavior on sorted data.
- `LOOKUP` returns the matching value from the aligned result vector or last row/column per Excel docs.
- `FORMULATEXT` returns the exact stored formula text, including the leading `=`.
- `FORMULATEXT` returns `#N/A` for cells without formulas and `#VALUE!` for non-reference arguments.

Must-cover tests:

- numeric sorted lookup
- text sorted lookup
- no-match below smallest item
- result-vector alignment checks
- top-left behavior for multi-cell reference
- raw formula preservation

Important note:

- Mixed-type approximate ordering is already called out as a broader lookup parity gap in `FORMULA_GAP_REPORT.md`. Keep this batch to documented numeric-only and text-only sorted fixtures unless live Excel evidence is added.

### Batch 20: Financial TVM Follow-Ons

Scope:

- `PPMT`
- `IPMT`
- `ISPMT`
- `EFFECT`
- `NOMINAL`
- `PDURATION`
- `NPV`

Why now:

- Extends already-shipped financial foundations (`PV`, `FV`, `PMT`, `NPER`, `RRI`).
- Mostly closed-form math with limited new infrastructure.
- High user value for common finance spreadsheets.

Recommended write scope:

- `src/engine/formula/function-groups/financial-tvm-follow-ons.ts` (new)
- `src/engine/formula/functions.ts`
- `src/engine/formula/__tests__/conformity-audit/function-groups/financial-tvm-follow-ons.test.ts` (new)
- `docs/formula-function-conformity-audit/batch-20-financial-tvm-follow-ons.md` (new)
- Optional helper touch points:
  - `src/engine/formula/function-groups/financial.ts`

Success criteria:

- `IPMT + PPMT = PMT` within an explicit tolerance for the same period and inputs.
- `ISPMT` follows straight-line principal semantics and sign conventions.
- `EFFECT` and `NOMINAL` enforce positive rates/period-count rules and round-trip within tolerance on representative fixtures.
- `PDURATION` rejects invalid growth inputs with Excel-style numeric errors.
- `NPV` follows Excel’s end-of-period discounting contract and does not silently absorb the initial outlay convention mistake.

Must-cover tests:

- period bounds for `IPMT` and `PPMT`
- `type=1` first-period corner case
- non-integer period-count coercion/truncation where documented
- `EFFECT` / `NOMINAL` inverse-ish sanity checks
- `PDURATION` invalid-domain cases
- `NPV` with initial outlay outside the function

### Batch 21: Array Light Spill And Reducers

Scope:

- `ARRAY_CONSTRAIN`
- `FLATTEN`
- `FREQUENCY`
- `SUMX2MY2`
- `SUMX2PY2`
- `SUMXMY2`

Why now:

- Reuses the already-shipped spill platform.
- Adds several missing array/misc functions without reopening array-of-arrays policy.
- Good value-to-risk ratio.

Recommended write scope:

- `src/engine/formula/function-groups/array-reducers.ts` (new)
- `src/engine/formula/functions.ts`
- `src/engine/formula/__tests__/conformity-audit/function-groups/array-reducers.test.ts` (new)
- `docs/formula-function-conformity-audit/batch-21-array-reducers.md` (new)
- `src/engine/__tests__/engine.test.ts`

Success criteria:

- `ARRAY_CONSTRAIN` truncates only and never pads.
- `FLATTEN` preserves argument order, row-major traversal, and empty-cell preservation.
- `FREQUENCY` returns a vertical array of length `bins + 1` and ignores blanks/text in the data array per Excel rules.
- The three `SUMX*` reducers enforce paired-shape rules and return the documented scalar numeric result.

Must-cover tests:

- spill anchor/child metadata for `ARRAY_CONSTRAIN`, `FLATTEN`, and `FREQUENCY`
- blocker `#SPILL!` and spill cleanup after unblock
- `FREQUENCY` empty bins array
- `FREQUENCY` duplicate bins
- paired-array shape mismatch for `SUMX*`
- scalar broadcast vs mismatched non-scalar behavior where lifting is intentionally allowed

### Batch 22: Engineering Unit Conversion

Scope:

- `CONVERT`

Why now:

- One function, high user value.
- Table-driven implementation lane with low interaction risk outside its own file.
- Good standalone assignment for a single agent.

Recommended write scope:

- `src/engine/formula/function-groups/engineering-convert.ts` (new)
- `src/engine/formula/functions.ts`
- `src/engine/formula/__tests__/conformity-audit/function-groups/engineering-convert.test.ts` (new)
- `docs/formula-function-conformity-audit/batch-22-engineering-convert.md` (new)

Success criteria:

- `CONVERT` is implemented from a table-driven unit catalog rather than scattered conditionals.
- Cross-category pairs return `#N/A`.
- Case-sensitive unit-code handling matches Microsoft docs.
- Metric and binary prefix handling works for supported units.
- Temperature affine conversions are correct.

Must-cover tests:

- temperature conversions
- mass and distance conversions
- information units with binary prefixes
- invalid unit code
- cross-category pair
- prefix misuse

### Batch 23: Complex Core

Scope:

- `COMPLEX`
- `IMREAL`
- `IMAGINARY`
- `IMABS`
- `IMARGUMENT`
- `IMCONJUGATE`
- `IMSUM`
- `IMSUB`

Why now:

- One shared parser/formatter helper unlocks several functions at once.
- Self-contained engineering lane.
- Useful foundation for later `IM*` follow-ons.

Recommended write scope:

- `src/engine/formula/function-groups/engineering-complex-core.ts` (new)
- `src/engine/formula/functions.ts`
- `src/engine/formula/__tests__/conformity-audit/function-groups/engineering-complex-core.test.ts` (new)
- `docs/formula-function-conformity-audit/batch-23-engineering-complex-core.md` (new)

Success criteria:

- Shared complex parser supports real-only, full complex, and pure-imaginary shorthand forms.
- Lowercase `i`/`j` suffix rules match docs, including mixed-suffix rejection.
- Output normalization matches Excel-style text conventions closely enough for deterministic tests.
- `IMABS` and `IMARGUMENT` return numeric scalars, while the others return normalized complex strings.

Must-cover tests:

- `COMPLEX` normalization
- `i` vs `j` suffix preservation
- uppercase suffix rejection
- malformed input `#NUM!`
- mixed-suffix `#VALUE!`
- principal-angle expectations for `IMARGUMENT`

### Batch 24: Matrix Algebra

Scope:

- `MMULT`
- `MDETERM`
- `MINVERSE`

Why now:

- Tight mathematical family with clear shared helpers.
- Natural follow-on after the spill platform and array-light batch.
- High leverage for later statistical/regression work.

Recommended write scope:

- `src/engine/formula/function-groups/matrix-algebra.ts` (new)
- `src/engine/formula/functions.ts`
- `src/engine/formula/__tests__/conformity-audit/function-groups/matrix-algebra.test.ts` (new)
- `docs/formula-function-conformity-audit/batch-24-matrix-algebra.md` (new)
- `src/engine/__tests__/engine.test.ts`

Success criteria:

- `MMULT` enforces compatible dimensions and spills the matrix result.
- `MDETERM` accepts only square numeric matrices and returns a scalar.
- `MINVERSE` accepts only square non-singular numeric matrices and spills the inverse.
- Singular-matrix and nonsquare-matrix error contracts are explicit and tested.

Must-cover tests:

- dimension mismatch
- nonsquare input
- singular matrix
- tolerance-based numeric expectations
- spill metadata for `MMULT` and `MINVERSE`
- downstream use of a spilled matrix result

### Batch 25: Financial Depreciation Core

Scope:

- `DB`
- `DDB`
- `VDB`

Why now:

- Focused family with shared book-value logic.
- Extends the already-shipped `SLN` / `SYD` foundation.
- Medium complexity but still single-lane work.

Recommended write scope:

- `src/engine/formula/function-groups/financial-depreciation.ts` (new)
- `src/engine/formula/functions.ts`
- `src/engine/formula/__tests__/conformity-audit/function-groups/financial-depreciation.test.ts` (new)
- `docs/formula-function-conformity-audit/batch-25-financial-depreciation.md` (new)

Success criteria:

- `DB` matches Microsoft examples, including partial first/last year handling via `month`.
- `DDB` respects the salvage floor and factor semantics.
- `VDB` covers both switch-to-straight-line behavior and `no_switch=TRUE`.
- Invalid period/factor/month cases return the documented Excel errors.

Must-cover tests:

- Microsoft worked examples
- salvage floor behavior
- `month` edge cases
- `factor` edge cases
- `VDB` crossover vs `no_switch`

### Batch 26: Database Criteria Aggregates

Scope:

- `DAVERAGE`
- `DCOUNT`
- `DCOUNTA`
- `DGET`
- `DMAX`
- `DMIN`
- `DPRODUCT`
- `DSTDEV`
- `DSTDEVP`
- `DSUM`
- `DVAR`
- `DVARP`

Why this makes the final main-wave slot:

- One shared `database + field + criteria` engine unlocks `12` Excel functions at once.
- Strong function-count payoff while still being a single coherent assignment.
- Existing aggregate criteria helpers should reduce risk.

Recommended write scope:

- `src/engine/formula/function-groups/database.ts` (new)
- `src/engine/formula/functions.ts`
- `src/engine/formula/__tests__/conformity-audit/function-groups/database.test.ts` (new)
- `docs/formula-function-conformity-audit/batch-26-database.md` (new)
- Optional helper touch points:
  - `src/engine/formula/function-groups/aggregates.ts`
  - `src/engine/formula/function-groups/shared.ts`

Success criteria:

- Database header matching, field selection, and criteria-row OR semantics match Excel’s documented model.
- The family shares one criteria-evaluation core rather than duplicating logic across 12 functions.
- `DGET` returns the single matching record and errors when zero or multiple records match.
- Sample vs population behavior is correct for `DSTDEV` / `DSTDEVP` and `DVAR` / `DVARP`.

Must-cover tests:

- field by name
- field by index
- multiple criteria rows as OR
- multiple criteria columns in a row as AND
- blank criteria cells
- computed criteria strings such as `">10"` and wildcard/text matching where applicable
- `DGET` zero-match and multi-match errors

## Future Candidates After This Wave

These are worth doing next, but are intentionally outside the capped 8-batch plan:

- complex follow-on ops:
  - `IMPRODUCT`, `IMDIV`, `IMSQRT`, `IMPOWER`, `IMLN`, `IMLOG10`, `IMLOG2`, `IMEXP`, trig/hyperbolic `IM*`
- statistics normal/lognormal lane:
  - `NORM.*`, `LOGNORM.*`, `PHI`, `Z.TEST`
- financial cumulative/iterative follow-ons:
  - `CUMIPMT`, `CUMPRINC`, `MIRR`, `RATE`, `IRR`, `XIRR`, `XNPV`
- French depreciation tail:
  - `AMORLINC`, `AMORDEGRC`

## Notes For The Next Assistant

- Use `FORMULA_GAP_REPORT.md` as the status truth.
- Use `docs/formula-function-unsupported/` as vendor-contract evidence, not as implementation-status truth.
- When a function lands, move its evidence into a new conformity doc for the implemented batch.
- Keep array/spill policy conservative. This wave should add functions, not reopen composition design.
