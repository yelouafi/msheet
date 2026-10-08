# Workbook Architecture Risk Assessment

Updated: 2026-08-23

## Purpose

This document records the architectural properties of `@msheet/workbook` that
make bugs more likely, ranked by how hard the resulting bug is to notice.

It is an assessment, not a scope. No code was changed while producing it. Where
a finding was verified by running the engine, the repro is included; where a
finding is a fragility rather than a live defect, it says so explicitly.

Current branch: `modular`

Original assessment baseline: `29c8a267` plus the then-uncommitted
`planConditionalFormatRuleIds` / `commitConditionalFormatRuleIds` reservation
change in `packages/workbook/src/WorkbookKernel.ts`.

Status refreshed through `88e726bd`, which fixed Finding 1. Counts and source
line references remain measurements from the original baseline unless stated
otherwise and will drift.

Authoritative architecture proposal:
[`immutable-workbook-command-transaction-refactor.md`](./immutable-workbook-command-transaction-refactor.md).
The older structural-edit handoff is retained only as historical context.

## The Dominant Failure Mode

Correctness in this package depends on derived structures — the formula recalc
plan, the caches, the Pivot result states — staying in sync with
`SpreadsheetDocumentState`. Nothing checks that they do.

When they drift, the engine does not throw and does not produce `#REF!`. It
produces a plausible, stale number. Most findings below are instances of that
one shape, which is why the highest-leverage remediation (see
[Recommended Remediation](#recommended-remediation)) is a differential check
rather than any individual fix.

## Severity Ranking

| # | Finding | Status | Failure mode |
|---|---------|--------|--------------|
| 1 | Unescaped composite string keys | **Fixed** (was live defect) | Silent staleness |
| 2 | Duplicated resolution semantics | Fragility | Silent staleness |
| 3 | Caller-supplied incremental correctness | Fragility | Silent staleness |
| 4 | No encapsulation boundary between features | Fragility | Invariant violation |
| 5 | Asymmetric planning discipline (insert vs delete) | Known gap | Preflight/commit divergence |
| 6 | Silent failure as the default idiom | Fragility | Bug presents as disabled UI or wrong value |
| 7 | Bounded loops that under-converge | Fragility | Silent wrong result at the bound |
| 8 | `CLAUDE.md` points at a directory that does not exist | Live defect | Contributors add tests nowhere |
| 9 | `JSON.stringify` as structural equality | Fragility | Cache false hit/miss |

---

## 1. Unescaped Composite String Keys

**Status: fixed in `88e726bd`. Was a live defect, reproduced against the real
engine.**

Fix landed as `parseSheetCellKey` in `packages/core/src/cell-address.ts`, applied
to all 12 decode sites. Regression coverage:
`packages/workbook/src/__tests__/sheet-name-key-encoding.test.ts` (9 cases, 7 of
which fail against the previous behavior). The original finding is retained
below for the record.

At the original assessment baseline, the universal formula-layer address was
`sheetId!row,col`, built by concatenation and taken apart with `key.split("!")`
in 11 non-test sites, including:

- `packages/workbook/src/recalc.ts:406` (`parseCellCoord` callers)
- `packages/workbook/src/recalc.ts:854` (`hasFormulaParseError`)
- `packages/workbook/src/recalc.ts:1204` (evaluation loop)

Exactly one original site attempted to handle the separator separately:
`createSpillFootprintKeys` at `packages/workbook/src/recalc.ts:194` used
`indexOf("!")` plus `slice`. All decode sites now use `parseSheetCellKey`.

The hazard is not hypothetical, because dependency keys are built from **sheet
names**, not sheet ids. `extractDependencies` emits
`sheetCellKey(sheetName, row, col)`, and `buildQualifiedDependencies`
(`packages/workbook/src/recalc.ts:317`) translates name to id by splitting on
`!`.

Sheet names are not validated against a character set:

- `renameSheet` (`packages/workbook/src/kernel-sheets-feature.ts:816`) checks
  emptiness, duplicate normalized key, and workbook-name collision only.
- The app passes the raw value through: `apps/msheet/src/ui/SheetTabs.tsx:309`
  dispatches `editName.trim()`.
- Excel permits `!` in worksheet names, so XLSX import reaches the same path.

### Repro

```ts
const engine = new SpreadsheetEngine();
const s1 = engine.getState().sheetOrder[0]!;
const s2 = engine.addSheet();

engine.renameSheet(s2, "Q1!Report");            // → true, accepted
engine.setCellInput(s2, 0, 0, "10");
engine.setCellInput(s1, 0, 0, "='Q1!Report'!A1 * 2");
// engine.getCellData(s1, 0, 0)?.value          → 20    correct

engine.setCellInput(s2, 0, 0, "50");
// engine.getCellData(s1, 0, 0)?.value          → 20    WRONG, expected 100
```

### Why it is invisible

The first evaluation is correct because evaluation resolves cell values through
`EvalContext.getCellValue`, which looks up `sheetNameToId` on the whole name.
Only the *graph* path splits the key. So the dependent cell computes once
correctly and then never updates again — there is no error state, no `#REF!`,
and no console output.

### Structural cause

A composite key encoded as a delimited string, with the delimiter legal inside
one of the components, and no single owner of the encode/decode pair.

### Fix applied

`sheetCellKey` had no matching decoder, so eleven call sites each improvised one
with `split("!")` and a twelfth used `indexOf("!")`. The coordinate suffix is
always `row,col` and can never contain the separator, so the sheet component is
everything before the **last** `!`:

```ts
export function parseSheetCellKey(key: string): [sheetKey: string, coordKey: string] {
  const separatorIndex = key.lastIndexOf("!");
  if (separatorIndex < 0) return [key, ""];
  return [key.slice(0, separatorIndex), key.slice(separatorIndex + 1)];
}
```

Rejecting `!` in sheet names was considered and dropped: Excel forbids only
`\ / ? * [ ] :`, so a character-set rule would fail to round-trip legitimate
XLSX files, and the formula tokenizer already handles the quoted
`'Q1!Report'!A1` form correctly. Sheet **ids** are equally unconstrained —
`workbook-document-validation.ts` places no charset rule on them — so the
decoder fix covers imported documents as well as renames.

The helper returns the whole key as the sheet part when no separator is
present, preserving the existing skip-on-lookup-miss behavior for malformed
keys.

---

## 2. Duplicated Resolution Semantics

**Status: fragility. Verified consistent today.**

Dependency extraction and evaluation each carry a complete, independent
implementation of the same reference semantics:

| Concept | Graph path | Evaluation path |
|---------|-----------|-----------------|
| Defined names | `buildQualifiedDependencies.resolveDefinedName` (`recalc.ts:317`) | `EvalContext.resolveDefinedName` (`recalc.ts:1041`) |
| Structured references | `getStructuredReferenceDependencyKeys` | `resolveStructuredReferenceFormulaResult` |
| Name cycle guarding | `resolvingNames` set | `resolvingDefinedNames` set |
| Scope / workbook qualification | duplicated | duplicated |
| Reference translation | `translateFormulaReferences` | `translateFormulaReferences` |

Both re-implement name translation, cycle guarding, scope resolution, and
workbook-qualified lookup. There is no shared source of truth and no
consistency assertion between them.

### Verification performed

Propagation was probed on each duplicated concept:

| Path | Initial | After dependency edit | Result |
|------|---------|----------------------|--------|
| Defined name (`=Rate*2`) | 20 | 100 | correct |
| Structured reference (`=SUM(Table1[Qty])`) | 30 | 80 | correct |
| Spill child read (`=C3*10`, spill shrinks) | 30 | 0 | correct |

So this is not broken today. It is recorded because it is the structural reason
finding 1 exists: the two paths disagreed about key encoding, and the
disagreement surfaced as a wrong value rather than a failure. Any future edit to
one path without the other reproduces that signature.

---

## 3. Caller-Supplied Incremental Correctness

**Status: fragility.**

`DocumentMutationOptions` (`packages/workbook/src/workbook-kernel-shared.ts:534`)
exposes nine fields, each of which is a correctness obligation transferred to the
caller, and each of which fails silently when wrong:

```ts
dirtyFormulaRoots?: Iterable<string>;
dirtyPivotSourceCells?: Iterable<string>;
dirtyPivotSourceRanges?: readonly { sheetId: string; range: CellRange }[];
dirtyPivotSourceTableIds?: Iterable<string>;
invalidateAllPivotSources?: boolean;
rebuildPivotResults?: boolean;
refreshAutomaticPivotSources?: boolean;
// plus recalc / reapplyFilters / formulaPlan from WriteCellsOptions
```

Specific hazards:

- An **incomplete** `dirtyFormulaRoots` produces stale downstream values.
  Passing nothing is correct-but-slow; passing a partial set is silently wrong.
- `formulaPlan: "rebuild"` versus dirty roots is a semantic distinction with no
  type-level guidance. Roots mean *this cell's value changed*; rebuild means
  *what existing formula text refers to has changed*. Getting it backwards
  produces stale graph **edges**, which persist indefinitely rather than
  resolving on the next edit.
- A mutation path that writes `sheet.cells` directly without calling
  `syncFormulaPlanCell` leaves the graph describing the previous formula.

There is no assertion, no development-mode validation, and no test that
compares an incremental result against a full recalculation.

---

## 4. No Encapsulation Boundary Between Features

**Status: fragility.**

`WorkbookKernelContext` (`packages/workbook/src/workbook-kernel-context.ts`)
declares **475 members**. The eight feature mixins total roughly **21,700
lines**, and all of them share the kernel's mutable fields directly through
`this`.

```
kernel-structure-feature.ts    3,558
kernel-cells-feature.ts        2,692
kernel-tables-feature.ts       2,319
kernel-range-move-feature.ts   2,183
kernel-objects-feature.ts      1,751
kernel-runtime-feature.ts      1,705
kernel-sheets-feature.ts       1,581
kernel-pivots-feature.ts         208
```

There is no ownership: `kernel-tables-feature.ts` can mutate
`formulaRecalcPlan`, the ID counters, or the Pivot orchestrator's inputs as
freely as `kernel-runtime-feature.ts` can.

The concrete consequence is that the recalc plan's five interlocking maps —
`graph`, `dependents`, `spillDependents`, `spillFootprints`, `spillChildren` —
must stay mutually consistent, are maintained by hand from several call sites
(`updateGraphEntry`, `removeGraphEntry`, `setTrackedSpillProjection`,
`seedTrackedSpillProjection`, `resetTrackedSpillProjections`), and are never
checked. Nothing asserts that `graph` and `dependents` are actual inverses.

Note: the mixin split itself is reasonable and the `WorkbookKernelContext` seam
makes cross-feature calls typed. The issue is that the seam grants *total*
access rather than a per-feature capability set.

---

## 5. Asymmetric Planning Discipline

**Status: known gap, now subsumed by the immutable command/transaction
refactor.**

Delete-cell shifts go through a canonical plan that is bound to source runtime
identity, runtime revision, and document identity, and is shared by preflight
and commit. Insert-cell shifts do not:
`createProjectedStructuredReferenceMutationPlan`
(`packages/workbook/src/kernel-structure-feature.ts:1612`) returns `null` unless
`edit.kind === "delete"`, and the insert apply path still derives participants
from live state.

Two mirror-image operations therefore have different correctness models, and
preflight/commit divergence — the exact bug class that motivated the delete
planner — remains open on the insert side.

The earlier tactical recommendation was to generalize the delete planner to
insert. That scope is superseded by
[`immutable-workbook-command-transaction-refactor.md`](./immutable-workbook-command-transaction-refactor.md):
insert and delete should become command-specific planners that both emit the
same generic sealed `PreparedWorkbookTransaction`. Finding 5 remains a useful
description of the current asymmetry, not the destination architecture.

---

## 6. Silent Failure as the Default Idiom

**Status: fragility.**

There are **83** bare `catch { … }` blocks in non-test code under
`packages/workbook/src`. The consequential ones sit on hot paths:

- `canDeleteCells` (`packages/workbook/src/kernel-structure-feature.ts:1526`)
  wraps its entire body and returns `false` on any throw. An internal planner
  bug presents as a permanently disabled menu item.
- The evaluation loop (`packages/workbook/src/recalc.ts:1229`) converts any
  thrown error into `#VALUE!`. A bug in a function pack is indistinguishable
  from a legitimate type error.
- `parseFormulaCell` failure records a parse-error string and skips the cell.
- `getAutomaticPivotRefreshSourceIds` treats a resolution throw as "dirty",
  which is the conservative direction, but still hides the throw.

The net effect is that internal defects are converted into plausible product
behavior instead of stack traces, which removes the primary signal a developer
would otherwise get.

---

## 7. Bounded Loops That Under-Converge

**Status: fragility.**

The spill fixpoint in `recalculate` (`packages/workbook/src/recalc.ts:1290`)
runs at most three passes:

```ts
for (let pass = 0; pass < 3; pass++) {
  recalculateOnce(sheets, sheetOrder, numeric, options, formulaPlan, null);
  const nextAliasSignature = getSpillAliasSignature(sheets, sheetOrder);
  if (nextAliasSignature === previousAliasSignature) { /* converged */ }
  // …rebuild and retry
}
formulaPlan.pendingDirtyKeys.clear();
return formulaPlan;   // falls through with whatever it has
```

On hitting the cap it returns the current state with no signal. That is a bound,
not a convergence proof: a spill chain that keeps changing topology produces a
wrong workbook silently.

For contrast, the other bounds in the package are correctness-safe — the
32-entry `deleteCellsAvailabilityCache` eviction and the 16,384-entry batch
parse cache only lose a cache hit.

---

## 8. `CLAUDE.md` Points at a Directory That Does Not Exist

**Status: live defect.**

`CLAUDE.md` states:

> Any change to engine logic (formulas, recalc, selection, editing, undo/redo,
> commands) must be validated with headless tests in
> `packages/engine/src/engine/__tests__/`.

There is no `packages/engine`. The workbook tests live in
`packages/workbook/src/__tests__/` (64 files). Every contributor and coding
agent following the project instructions is aimed at a path that is not there,
which weakens the one control the repo names as its primary safety net.

`CLAUDE.md` also describes the engine as a "self-contained module" where "every
production import resolves inside `packages/engine/src/engine/`" — the workspace
has since been split into the current `packages/*` layout, so that paragraph
needs rewriting rather than a path substitution.

---

## 9. `JSON.stringify` as Structural Equality

**Status: fragility. No live defect found.**

38 non-test sites use `JSON.stringify` for structural equality or as a cache
key, including:

- `packages/workbook/src/kernel-structure-feature.ts:1538` — the
  `deleteCellsAvailabilityCache` key
- `packages/workbook/src/pivot/cache.ts` — `haveSamePivotSourceBinding`
- `packages/workbook/src/pivot/source-snapshot.ts` — snapshot comparison
- `packages/workbook/src/fill.ts` — cell payload equality

`JSON.stringify` is key-order sensitive and drops `undefined`. Every current
site is safe because its input first passes through a normalizer that fixes key
order — `normalizePivotSourceBinding`, `captureWorkbookCellTransferPayload`, or
an object literal with a fixed shape.

That safety is a convention, not a constraint. One object literal built by
spread instead of a normalizer turns a cache into a source of wrong answers,
and nothing in the type system or tests would catch it.

---

## Recommended Remediation

Ordered by leverage, not by finding number.

### R1. Differential recalculation check in development builds

After any incremental recalculation, run a full recalculation into a scratch
copy of the sheets and diff the resulting values. Fail loudly on mismatch.

This mechanism would have caught the original Finding 1 and continues to cover
Findings 2, 3, 6, and 7, because each presents as *incremental result ≠ full
result*. It is the cheapest item on this list relative to what it covers.

Suggested shape: a `validateIncrementalRecalc` flag on `EngineOptions`, enabled
in the workbook test setup and in the app's development build only, with the
comparison living next to `recalculate` in `packages/workbook/src/recalc.ts`.

Acceptance: an intentionally incomplete `dirtyFormulaRoots` in a test causes a
failure rather than a passing assertion on a stale value.

### R2. Remove the separator hazard structurally — DONE

Implemented as option 1: one owned decoder, `parseSheetCellKey`, now owns
delimiter parsing, and all 12 decode sites route through it. See Finding 1,
“Fix applied.”

Option 2 (validating sheet names against a character set) was rejected as an
XLSX round-trip regression.

Remaining follow-up, not yet done: nothing prevents a future site from
open-coding `split("!")` again. A lint rule banning the literal outside
`cell-address.ts` would close that.

### R3. Assert the graph/dependents inverse

In development builds, after plan mutations, assert that `graph` and
`dependents` are exact inverses and that every `spillChildren` entry is a subset
of its `spillFootprints` entry. This pins the invariant that five hand-maintained
maps depend on, and is a few lines.

### R4. Correct `CLAUDE.md`

Rewrite the engine paragraph for the current workspace layout and point the
testing requirement at `packages/workbook/src/__tests__/`. One-line severity,
but it is currently misdirecting every contributor.

### R5. Narrow the silent-catch surface

Not a global refactor. Target the two paths where a swallowed throw becomes
product behavior:

- `canDeleteCells` — distinguish "planner says no" from "planner threw".
- The evaluation loop — distinguish a formula-level error from an engine
  defect, at minimum behind a development-mode rethrow.

### R6. Constrain `JSON.stringify` equality

Require that any value compared or keyed by `JSON.stringify` first passes
through a named normalizer. This is enforceable with a lint rule or, more
simply, by wrapping the pattern in one shared helper that takes a normalizer.

## Scope of the Tactical Remediations

R1–R6 are immediate safety work that can land before or in parallel with the
larger immutable command/transaction migration. They are not an alternative to
that migration.

The following remain excluded from this tactical remediation batch:

- Redesigning `updateDocument` into a general transaction primitive. This is now
  part of the authoritative architecture proposal, but it should not be smuggled
  into a small R1–R6 safety patch.
- Splitting the feature mixins or narrowing `WorkbookKernelContext` into
  per-feature capability interfaces. Finding 4 is recorded as context for why
  invariant assertions (R3) matter. Capability narrowing follows explicit
  mutation authority later in the architecture migration.
- Deduplicating the graph and evaluation resolution paths (finding 2). R1 makes
  their divergence detectable immediately; later consolidation remains a
  separate design decision.
- Any Pivot, XLSX, or renderer work.

## Validation Targets for Remediation

```sh
npm --workspace @msheet/workbook run build
npm --workspace @msheet/workbook run test
npm --workspace @msheet/session run build
npm --workspace @msheet/session run test
npm run check
git diff --check
```

Focused test homes:

- `packages/workbook/src/__tests__/sheet-name-key-encoding.test.ts` — committed
  Finding 1/R2 regression coverage.
- `packages/workbook/src/__tests__/incremental-recalc-parity.test.ts` — proposed
  R1 coverage.
- Existing recalc and spill suites for R3 regression coverage.

## Method

Findings were produced by reading the package source and by running probes
against the built engine through `vitest` in `packages/workbook`. Probe files
were temporary and removed. Finding 1's remediation and regression coverage
were committed in `88e726bd`.

Claims are labelled:

- **Live defect** — reproduced, with the repro included.
- **Fixed** — a formerly live defect with committed regression coverage.
- **Known gap** — already recorded in another document.
- **Fragility** — no defect found today; recorded because the structure makes
  one likely and undetectable.

Counts (`475` context members, `83` catch blocks, `38` stringify sites, the 11
formerly unsafe split sites, and mixin line counts) were measured against the
original assessment baseline and will drift.
