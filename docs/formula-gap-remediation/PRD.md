# Implemented Formula Gap Remediation PRD

## Goal

Close the current parity gap for **already implemented** worksheet functions in the `msheet` engine using the same harness-driven strategy we used for the unsupported-function inventory:

1. treat the implemented-function audit docs as the contract surface,
2. remediate engine behavior against that contract,
3. validate through deterministic headless conformity tests,
4. parallelize work across small, agent-sized batches with explicit write-scope boundaries.

This program is execution-oriented. The machine-readable task manifest lives in [`tasks.json`](./tasks.json).

## Current State

The current implemented-function evidence sweep in [`FORMULA_GAP_REPORT.md`](../../FORMULA_GAP_REPORT.md) covers `203` audited function rows across `9` implemented-function batch reports. The biggest remaining parity themes are:

- date-system compatibility and pre-1900 serial behavior,
- aggregate coercion,
- text-function mismatches (`SEARCH`, `CONCATENATE`, `TRIM`, `CHAR`, `CODE`, etc.),
- lookup semantics (`INDEX`, approximate match, `XMATCH` / `XLOOKUP` modes, `FILTER` coercion),
- numeric edge contracts (`POWER`, `ROUND`, reciprocal trig, `LOG` / `LN` / `MOD` / `QUOTIENT` / random helpers),
- cross-cutting harness and parser gaps (`{...}` array constants, deterministic defaults, coverage integrity).

## In Scope

- Engine fixes for **supported / already implemented** formula functions.
- Conformity-harness and parser work required to make existing contract cases meaningful and deterministic.
- Coverage / CI hardening for the implemented-function audit suite.
- Final audit-doc refresh after code changes land.

## Out of Scope

- Unsupported-function implementation work documented under [`docs/formula-function-unsupported/`](../../docs/formula-function-unsupported).
- UI / rendering-layer parity work.
- Explicitly excluded legacy compatibility surfaces (code pages, DBCS / byte-count text semantics, other documented non-goals).
- Host / service-coupled unsupported functions such as `RTD`, `STOCKHISTORY`, `WEBSERVICE`, etc.
- `SUBTOTAL` / `AGGREGATE` visibility-state semantics (hidden rows, filtered rows, nested aggregate suppression) pending a separate review of the evaluation-context model needed to support them correctly.

## Sources Of Truth

Agents must treat the following as the contract inputs for this program:

- [`FORMULA_GAP_REPORT.md`](../../FORMULA_GAP_REPORT.md)
- [`docs/formula-function-conformity-audit/`](../../docs/formula-function-conformity-audit)
- [`docs/formula-function-conformity-audit/audit-review-findings.md`](../../docs/formula-function-conformity-audit/audit-review-findings.md)
- [`src/engine/formula/__tests__/conformity-audit/`](../../src/engine/formula/__tests__/conformity-audit)
- the relevant engine modules under [`src/engine/formula/`](../../src/engine/formula)

## Execution Model

### Harness-First

This program is harness-driven:

1. start from the existing audit doc + audit test contract,
2. confirm the failing / divergent behavior,
3. fix engine logic,
4. re-run the narrow conformity batch,
5. only then widen validation or update evidence docs.

### Contract Freeze

For remediation tasks, the existing batch audit docs and existing batch audit tests are the contract surface.

Default rule:

- **Do not edit existing contract tests or expected values to make a task pass.**

Allowed exception:

- The dedicated `INFRA-*` tasks in [`tasks.json`](./tasks.json) may edit harness / coverage / parser infrastructure because that is their explicit scope.

If an agent believes an existing audit case is wrong, ambiguous, or too weak, the agent must:

1. stop short of changing the contract,
2. report the suspected contract problem,
3. leave the remediation task unresolved rather than silently weakening the test.

### Parallel Lanes

Tasks are organized into **lanes**. Tasks in different lanes may run in parallel. Tasks in the same lane should run sequentially because they share write scopes.

| Lane | Primary Write Scope | Notes |
| --- | --- | --- |
| `infra` | `src/engine/formula/__tests__/conformity-audit/`, parser/tokenizer infra | Contract plumbing and coverage integrity |
| `aggregates` | `src/engine/formula/function-groups/aggregates.ts` | Run one task at a time in this lane |
| `date` | `src/engine/formula/function-groups/date.ts`, `src/engine/temporal.ts` | Date-system fixes |
| `conversion` | `src/engine/formula/function-groups/conversion.ts` | Locale / parsing value-layer functions |
| `information` | `src/engine/formula/function-groups/information.ts` | Predicate semantics |
| `logical` | `src/engine/formula/function-groups/logical.ts`, `src/engine/formula/lambda.ts` | Control-flow semantics |
| `text` | `src/engine/formula/function-groups/text.ts` | Text parity fixes |
| `lookup` | `src/engine/formula/function-groups/lookup.ts`, `src/engine/formula/array-lifting.ts` | Lookup + dynamic-array semantics |
| `math` | `src/engine/formula/function-groups/math.ts` | Run one task at a time in this lane |
| `docs-sync` | batch evidence docs + gap report | Final reconciliation only |
| `ops` | workflow / package-level automation | CI consumer |

### Task Size

Each task should be small enough for one agent to:

- load the relevant audit docs,
- understand the failing contract,
- patch the engine,
- run narrow validation,
- and either complete confidently or report a blocker,

without needing the context of the entire formula engine.

## Validation Policy

Every task in [`tasks.json`](./tasks.json) must include:

- exact validation commands,
- explicit owned formulas / behaviors,
- clear write-scope boundaries,
- success criteria that do **not** depend on weakening the contract.

The minimum validation rule is:

1. run the narrowest relevant conformity batch test file(s),
2. run any dedicated harness / parser test files owned by the task,
3. ensure no new failures are introduced in that scope.

For engine-remediation tasks, “success” means:

- the owned contract cases pass,
- existing contract tests were not weakened,
- unrelated failures in the same batch were not converted into new regressions.

For infra tasks, “success” means:

- the harness / parser / coverage invariant is improved,
- the owned infrastructure test files pass,
- downstream audit batches affected by that invariant stop failing for infrastructure reasons.

## Blocker Policy

Agents must **report instead of guessing** when they hit any of the following:

- the task cannot be completed without redefining the contract,
- the audit doc and the audit test disagree,
- the correct behavior is underdocumented and not recoverable from authoritative sources,
- the required change would bleed into unsupported-function scope,
- another active task already owns the same write scope.

## Final Reconciliation

After enough remediation tasks land, run a final docs-sync pass to:

- refresh the relevant implemented-function batch docs,
- refresh the project-level counts in [`FORMULA_GAP_REPORT.md`](../../FORMULA_GAP_REPORT.md),
- and record any remaining known blockers that are still genuinely open.

That docs-sync work is intentionally separated into its own lane so the engine-fix tasks can stay small and parallel-friendly.
