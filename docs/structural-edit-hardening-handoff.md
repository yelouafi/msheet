# Structural-Edit Hardening Handoff

Updated: 2026-08-23

> **Superseded:** This tactical handoff is retained as historical context, but
> its recommended next scope is no longer authoritative. Continue from
> [`immutable-workbook-command-transaction-refactor.md`](./immutable-workbook-command-transaction-refactor.md),
> which addresses the underlying document-mutation architecture exposed by the
> repeated structural-edit assessments.

## Purpose

This document records where the structural-edit hardening work actually ended,
why the work temporarily expanded into `getState`, history restoration, and
document construction, and the next bounded implementation scope.

The historical recommendation, now superseded, was:

> Resume the structural-edit planner. Generalize it from delete-only to bounded
> cell-lane insert/delete, covering direct insertion, insert-copied cells, and
> insert-cut cells. Do not resume broad `getState` or document-ingress work.

Current branch: `modular`

Implementation baseline commit: `0a5cee4e`

At the time this historical handoff was first written, the implementation
worktree was clean before the documentation files were added.

## How We Got Here

The hardening sequence was:

1. Extract cell/range transfer bundles into workbook-owned commands.
2. Preserve metadata and references through copy, cut, paste, sorting, and
   shifting.
3. Implement atomic range moves and insert-cut cells.
4. Implement insert-copied cells.
5. Harden delete-cells semantics and persistence round trips.
6. Repeated delete assessments exposed preflight/commit divergence and
   ordering-dependent structured-reference behavior.
7. Introduce a canonical, revision-bound delete mutation plan.
8. Assessment then exposed broader ownership escape hatches through public live
   state and restoration APIs.
9. Harden the public `getState` boundary, replace public restoration with opaque
   engine-owned checkpoints, and remove engine `replaceDocument`.
10. Harden the remaining external document-construction boundary and mutation /
    construction parity.

Useful commits, in chronological order:

- `c0c7c5be`: workbook-owned cell/range transfer primitives.
- `72bb7a3d`: metadata/reference preservation and metamorphic coverage.
- `6e8a762d`: atomic reference-aware range move/cut foundation.
- `2bc6960e`: insert-cut cells.
- `7eee5f4a`: insert-copied cells.
- `0e55d6e3`, `5f51a817`, `01de726d`: delete-cells vertical and ambiguity guards.
- `cd824dce`, `bc83df49`: projected structured-reference/delete planner.
- `180701b5`: compile-time and runtime public read-only views.
- `29c8a267`: opaque history checkpoints and engine `replaceDocument` removal.
- `0a5cee4e`: strict document construction and mutation parity hardening.

## What Is Complete

### Range mutation verticals

The workbook/session stack has end-to-end coverage for:

- copy/paste bundles;
- cut/move bundles;
- insert-cut cells;
- insert-copied cells;
- delete cells with up/left shifts;
- formulas and structured references;
- tables and stable column identity;
- conditional formats and data validation;
- borders, merges, comments, hyperlinks, and other cell metadata;
- Pivot sources/tables/runtime synchronization;
- native `.msheet` and XLSX bridge round trips;
- session undo/redo and browser smoke coverage.

The relevant entry points are primarily in:

- `packages/workbook/src/kernel-range-move-feature.ts`
- `packages/workbook/src/kernel-structure-feature.ts`
- `packages/workbook/src/range-move-bundle.ts`
- `packages/session/src/clipboard-actions.ts`
- `packages/session/src/structural-session.ts`

### Public read ownership

The public `SpreadsheetEngine.getState()` boundary is no longer a raw mutable
escape hatch:

- `SpreadsheetEngineApi.getState()` returns `WorkbookReadView<T>` /
  `DeepReadonly<T>` at compile time.
- `SpreadsheetEngine` wraps live object reads in a lazy runtime read-only proxy.
- The public API has an exhaustive object-return ownership classification, so a
  newly added object-returning method requires an explicit ownership decision.
- Owned/cloneable data continues to use `createDocumentSnapshot()`,
  `createWorkbookDocument()`, or focused snapshot APIs.

Relevant files:

- `packages/core/src/readonly.ts`
- `packages/workbook/src/readonly-runtime-view.ts`
- `packages/workbook/src/spreadsheet-engine-api.ts`
- `packages/workbook/src/SpreadsheetEngine.ts`
- `packages/workbook/src/__tests__/readonly-runtime-view.test.ts`

Internal `WorkbookKernelContext.state` remains mutable by design. Attempting to
make every internal engine read deeply immutable was not the goal and should not
be resumed as a global refactor.

### History and document replacement

Engine `replaceDocument` is gone. Session undo/redo now stores opaque,
engine-issued `WorkbookHistoryCheckpoint` handles whose payloads live in a
private `WeakMap` and are bound to their source runtime.

`replaceSpreadsheetRuntimeDocument` still exists in the app host. It is not the
old engine mutation API: it constructs and installs a new engine/session runtime
for file opening/import, which is the intended app-owned file-I/O boundary.

Relevant files:

- `packages/workbook/src/history-checkpoint.ts`
- `packages/session/src/history.ts`
- `packages/workbook/src/__tests__/history-checkpoint-contract.test.ts`
- `apps/msheet/src/store/spreadsheet-runtime.ts`

### Construction boundary

`SpreadsheetEngine.fromDocument(...)` and initial-document construction now
validate hostile/ambiguous input before normalization or publication. The same
core invariants are enforced by mutation paths.

This includes IDs, storage keys, sheet order, ranges, tables, names, merges,
borders, conditional formats, data validation, pivots, sheet objects/charts,
generated-ID planning, grid expansion, and row-sort metadata planning.

Relevant files:

- `packages/workbook/src/workbook-document-validation.ts`
- `packages/workbook/src/generated-id.ts`
- `packages/workbook/src/__tests__/document-construction-validation.test.ts`
- `packages/workbook/src/__tests__/mutation-construction-parity.test.ts`

The final independent construction assessment returned
`ASSESSMENT_CLEAR`. At that point validation included the core, workbook,
session, workbook-XLSX, and native `.msheet` suites, plus `npm run check` and
`git diff --check`.

## The Unfinished Architectural Work

The canonical planner is still explicitly delete-only:

```ts
/** Canonical delete-only transaction plan shared by preflight and commit. */
export interface CellShiftDeleteMutationPlan
  extends ProjectedStructuredReferenceMutationPlan {
  // ...
}
```

See `packages/workbook/src/projected-structured-reference-mutation.ts`.

`createProjectedStructuredReferenceMutationPlan(...)` in
`packages/workbook/src/kernel-structure-feature.ts` returns `null` unless
`edit.kind === "delete"`.

For delete-cell shifts, the plan currently provides:

- a canonical frozen edit;
- source runtime identity and revision;
- source document identity binding;
- one command-local before-document snapshot;
- projected sheets, names, objects, tables, Pivot state, and structured-reference
  patches;
- conflict/preflight results;
- an indexed structured-reference owner scan;
- stale, foreign, mismatched, and tampered-plan rejection;
- reuse of the same projection by preflight and commit.

Insert-cell shifts do not use that complete plan. They still derive several
participants from live state during the apply path. Insert-copy and insert-cut
wrap larger operations in snapshot/deferred-publication rollback, but their
initial structural insertion is not yet based on the same canonical plan as
delete.

That is the original architectural thread to resume.

## Recommended Next Bounded Scope

### Goal

Generalize the delete-only plan into a canonical bounded cell-shift mutation
plan supporting both:

- `insert` with `down` or `right` shifting;
- `delete` with `up` or `left` shifting.

Carry it end to end through all bounded insertion consumers:

1. direct `canInsertCells` / `insertCells`;
2. insert-copied cells through `placeRangeBundle`;
3. insert-cut cells through `moveRangeBundle`;
4. existing delete paths without regression.

The likely type direction is `CellShiftMutationPlan`, with delete-specific
fields represented explicitly only when the edit semantics require them. Do not
retain a misleading delete-only name after insert planning is supported.

### Required contracts

The scope is complete when:

- Preflight and commit consume the exact same normalized edit and planned
  participant outputs.
- No participant re-projects against a partially mutated live document.
- A plan is bound to its source runtime, revision, and document identity.
- Stale, foreign, mismatched, or forged plans fail closed without publication.
- Insert overflow and indivisible-owner checks remain preflight-only failures.
- Formula/name, table, CF, DV, Pivot, merge, border, and sheet-object semantics
  are planned from one before-edit coordinate space.
- Insert-copy and insert-cut publish once and roll back completely on any later
  failure.
- Undo/redo and format round trips restore equivalent documents.
- Existing delete semantics and warm owner-index behavior do not regress.

### Performance constraint

Do not generalize the planner by casually adding multiple full-document clones
or scans.

The current delete plan owns one full before-document clone, and the range
placement/move commands already have rollback needs. The implementation should:

- reuse one command-local snapshot where a snapshot is genuinely required;
- avoid cloning once for availability, again for planning, and again for
  commit;
- preserve the structured-reference owner index/cache behavior;
- add or extend a large-document planning benchmark or bounded-work assertion;
- distinguish warm availability checks from actual command execution.

If a sparse patch/draft representation is introduced, keep it local to bounded
cell shifts. Do not turn this scope into a universal workbook transaction
framework.

### Explicit exclusions

Do not include these in the next scope:

- whole-row insertion/deletion;
- whole-column insertion/deletion;
- redesigning general move-reference semantics beyond the insertion substep;
- a universal transaction system for every workbook command;
- global removal or replacement of `getState`;
- further public-read membrane work without a demonstrated hole;
- more document-construction/import hardening;
- XLSX or native-format feature expansion;
- unrelated session/renderer migration.

Whole-axis edits can be the following bounded scope after the cell-lane planner
has proved the participant/transaction shape.

## Suggested Implementation Order

1. Characterize existing insert behavior and performance with focused tests.
2. Generalize the plan envelope and source-binding contract without changing
   delete behavior.
3. Plan insert projections from the same before-edit state.
4. Thread the plan through direct insert, place-range, and move-range paths.
5. Remove insert-path recomputation that the plan supersedes.
6. Add stale/foreign/atomicity/round-trip/performance coverage.
7. Run the focused suites and broad boundary validation.

Avoid an infrastructure-only endpoint: the scope should finish with all three
user-visible bounded insert paths using the planner.

## Validation Targets

At minimum:

```sh
npm --workspace @msheet/workbook run build
npm --workspace @msheet/workbook run test
npm --workspace @msheet/session run build
npm --workspace @msheet/session run test
npm --workspace @msheet/workbook-xlsx run test
npm --workspace @msheet/msheet-format run test
npm run check
git diff --check
```

Also run the focused app/webview range-mutation smoke suite if app/session wiring
changes. Follow the repo-local `msheet-bun-webview` skill for browser validation.

Likely focused test homes:

- `packages/workbook/src/__tests__/cell-shifts.test.ts`
- `packages/workbook/src/__tests__/range-delete-cells.test.ts`
- `packages/workbook/src/__tests__/range-placement-bundle.test.ts`
- `packages/workbook/src/__tests__/insert-cut-range-move.test.ts`
- `packages/workbook/src/__tests__/range-move-atomic-contract.test.ts`
- `packages/session/src/__tests__/insert-copy-cells-invariants.test.ts`
- `packages/session/src/__tests__/insert-cut-cells-invariants.test.ts`
- `packages/session/src/__tests__/delete-cells-invariants.test.ts`
- the existing `.msheet`, workbook-XLSX, and webview range-mutation round trips.

## Known Adjacent Risk, Not Automatically In Scope

Generic `updateDocument(...)` mutates current engine state before notification
and persistence and is not a general transaction primitive. Some range bundle
commands compensate through deferred publication and explicit rollback.

This is real architectural debt, but it should only be expanded into a separate
scope if the bounded cell-shift planner cannot guarantee its atomic contract
locally. Do not use it as a reason to redesign every workbook mutation now.

## Working Agreement for the Next Session

- Keep the scope bounded and take it end to end.
- Delegation is optional; use a reasonable number of fresh agents only for
  independent, relevant work.
- Do not reuse agents carrying unrelated/noisy context.
- Do not invoke the `assess` skill while implementation is still in progress.
- Only the root/orchestrating agent may invoke the `assess` skill; subagents must
  be told explicitly not to use it.
- Before assessment, finish implementation, focused tests, and broad validation.
- Define assessment against the contracts and exclusions above so it does not
  expand into an endless adjacent-hardening quest.
- If assessment finds an adjacent systemic issue, record it separately unless
  it directly violates this scope's acceptance criteria.

## One-Sentence Restart Prompt

Use this in the new session:

> Read `docs/structural-edit-hardening-handoff.md`, inspect the current planner
> and insert paths, then implement the recommended bounded cell-shift planner
> scope end to end. Keep the stated exclusions, do not use the assess skill
> during implementation, and ensure subagents never invoke assess.
