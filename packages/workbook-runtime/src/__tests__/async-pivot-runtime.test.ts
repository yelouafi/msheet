import { expect, it, vi } from "vitest";
import { synchronousPivotComputationExecutor, type PivotComputationExecutor } from "@msheet/pivot";
import { WorkbookRuntime } from "../WorkbookRuntime";
import type { WorkbookCommand } from "../commands";

const definition = {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
const source = {kind: "range" as const, sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual" as const};
const create: WorkbookCommand = {kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0}, source, definition};

function executionHost() {
  const host = {hold: false, consumeBudget: false, headroom: undefined as number | undefined, allocations: [] as number[], calls: 0, cancellations: 0, releases: [] as (() => void)[]};
  const executor: PivotComputationExecutor = {execute(input, options) {
    host.calls++; host.allocations.push(options?.allocationLimit ?? -1);
    const reserved = host.headroom !== undefined ? (options?.allocationLimit ?? 0) - host.headroom : host.consumeBudget ? (options?.allocationLimit ?? 0) - 5_000 : undefined;
    const execution = synchronousPivotComputationExecutor.execute(input, options);
    if (!host.hold) return execution;
    const gate = new Promise<void>(resolve => {host.releases.push(resolve);});
    return {result: Promise.all([execution.result, gate]).then(([output]) => output),
      get allocatedCells() {return reserved ?? execution.allocatedCells;}, cancel() {host.cancellations++; execution.cancel();}};
  }};
  return {host, executor};
}

async function fixture(withPivot = true) {
  const {host, executor} = executionHost();
  const runtime = new WorkbookRuntime({rows: 20, cols: 12, pivotComputationExecutor: executor}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"},
  ]});
  if (withPivot) expect((await runtime.execute(create)).status).toBe("committed");
  return {runtime, host, executor};
}

it("keeps non-Pivot commands in their queue turns when an executor is configured", async () => {
  const {runtime, host} = await fixture(false);
  const outcomes = await Promise.all([runtime.execute({kind: "sheet.create", name: "Third"}), runtime.execute({kind: "sheet.create", name: "Fourth"})]);
  expect(outcomes.map(result => result.status)).toEqual(["committed", "committed"]);
  expect(host.calls).toBe(0);
});

it("keeps new-sheet Pivot creation private until the executor completes", async () => {
  const {runtime, host} = await fixture(false), before = runtime.snapshot();
  host.hold = true;
  const pending = runtime.execute({kind: "pivot.createOnNewSheet", name: "New report", sheetName: "New sheet", source, definition});
  await vi.waitFor(() => expect(host.releases).toHaveLength(1));
  expect(runtime.snapshot()).toBe(before);
  host.hold = false; host.releases[0]();
  const outcome = await pending;
  expect(outcome.status).toBe("committed");
  expect(runtime.read().state.document.sheetOrder).toHaveLength(3);
  expect(runtime.read().state.calculation.pivots["pivot-1"].sourceSnapshot.records).toHaveLength(2);
});

it("preserves unrelated edits while completing refresh against the current version", async () => {
  const {runtime, host} = await fixture();
  const resultBefore = runtime.read().state.calculation.pivots["pivot-1"];
  host.hold = true;
  const submission = runtime.submit({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  const pending = submission.result;
  await vi.waitFor(() => expect(host.releases).toHaveLength(1));
  expect((await runtime.execute({kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false})).status).toBe("committed");
  const afterEdit = runtime.snapshot();
  host.hold = false; host.releases[0]();
  const refreshed = await pending;
  expect(refreshed.status).toBe("committed");
  expect(host.calls).toBe(2); // Creation and refresh; re-preparation reuses computation.
  expect(runtime.snapshot().document().sheets["sheet-1"].showGridlines).toBe(false);
  expect(runtime.read().state.calculation.pivots["pivot-1"].resultRevision).toBe(resultBefore.resultRevision + 1);
  if (refreshed.status !== "committed") throw Error(refreshed.status);
  expect(refreshed.commit.before).toBe(afterEdit);
  expect(refreshed.commit.origin).toEqual({kind: "command", identity: submission.identity});
  const afterRefresh = runtime.snapshot().document();
  await runtime.restore(refreshed.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(afterEdit.document());
  await runtime.restore(refreshed.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(afterRefresh);
});

it("history restoration cancels pending work without waiting for the host", async () => {
  const {runtime, host} = await fixture();
  const before = runtime.snapshot();
  const edit = await runtime.execute({kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false});
  if (edit.status !== "committed") throw new Error("Expected history entry");
  host.hold = true;
  const pending = runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  await vi.waitFor(() => expect(host.releases).toHaveLength(1));
  expect((await runtime.restore(edit.commit.history, "undo")).status).toBe("committed");
  expect(await pending).toMatchObject({status: "rejected", code: "canceled"});
  expect(host.cancellations).toBe(1);
  expect(runtime.snapshot().document()).toEqual(before.document());
  host.releases[0]();
  await Promise.resolve();
  expect(runtime.snapshot().document()).toEqual(before.document());
});

it("settles a batch's final source and restores the complete result with one history entry", async () => {
  const {runtime, host} = await fixture();
  const before = runtime.read().state, calls = host.calls;
  let publications = 0; runtime.subscribe(() => publications++);
  const result = await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "pivot.refresh", pivotIds: ["pivot-1"]},
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "33"}]},
  ]});
  expect(result.status).toBe("committed"); expect(publications).toBe(1);
  expect(host.calls).toBeGreaterThan(calls + 1);
  const after = runtime.read().state;
  expect(after.calculation.pivots["pivot-1"].sourceSnapshot.records[0].amount).toEqual({kind: "number", value: 33});
  expect(after.calculation.pivots["pivot-1"].resultRevision).toBe(before.calculation.pivots["pivot-1"].resultRevision + 1);
  if (result.status !== "committed") return;
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});

it("rolls back suspended creation when a later batch member fails", async () => {
  const {runtime, host} = await fixture(false), before = runtime.snapshot();
  expect(await runtime.execute({kind: "workbook.batch", commands: [create, {kind: "sheet.delete", sheetId: "missing"}]})).toMatchObject({status: "rejected"});
  expect(host.calls).toBe(1); expect(runtime.snapshot()).toBe(before);
});

it("uses the executor for definition edits, slicer selection and retained sheet copies", async () => {
  const {runtime, host} = await fixture();
  let calls = host.calls;
  expect((await runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...definition, rowFieldIds: ["amount"]}}]})).status).toBe("committed");
  expect(host.calls).toBeGreaterThan(calls); calls = host.calls;
  expect((await runtime.execute({kind: "slicer.create", definition: {sheetId: "sheet-1", name: "Amounts", zIndex: 0,
    anchor: {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 200, height: 100},
    slicer: {sourceId: "pivot-source-1", fieldId: "amount", pivotTableIds: ["pivot-1"]}}})).status).toBe("committed");
  expect((await runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 3}]})).status).toBe("committed");
  expect(host.calls).toBeGreaterThan(calls); calls = host.calls;
  expect((await runtime.execute({kind: "sheet.duplicate", sheetId: "sheet-1", beforeSheetId: null})).status).toBe("committed");
  expect(host.calls).toBeGreaterThan(calls); calls = host.calls;
  expect((await runtime.execute({kind: "sheet.duplicate", sheetId: "sheet-2", beforeSheetId: null})).status).toBe("committed");
  expect(host.calls).toBeGreaterThan(calls);
});

it("retains the selected execution policy after document loading", async () => {
  const {runtime} = await fixture(), {host, executor} = executionHost();
  const loaded = WorkbookRuntime.fromDocument(runtime.snapshot().document(), {pivotComputationExecutor: executor}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") return;
  expect((await loaded.runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]})).status).toBe("committed");
  expect(host.calls).toBe(1);
});

it("recomputes refreshed source data instead of publishing the earlier capture", async () => {
  const {runtime, host} = await fixture();
  host.hold = true;
  const pending = runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  await vi.waitFor(() => expect(host.releases).toHaveLength(1));
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "33"}]})).status).toBe("committed");
  const beforeRefresh = runtime.snapshot();
  host.hold = false; host.releases[0]();
  const refreshed = await pending;
  expect(refreshed.status).toBe("committed"); expect(host.calls).toBe(3);
  // Every Pivot calculation gets its own allowance, so the restarted one is not given less than the first.
  expect(host.allocations[2]).toBe(host.allocations[1]);
  expect(runtime.read().state.calculation.pivots["pivot-1"].sourceSnapshot.records[0].amount).toEqual({kind: "number", value: 33});
  if (refreshed.status !== "committed") throw Error(refreshed.status);
  expect(refreshed.commit.before).toBe(beforeRefresh);
  const after = runtime.snapshot().document();
  expect(WorkbookRuntime.fromDocument(after, {}, () => {}).status).toBe("loaded");
  await runtime.restore(refreshed.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(beforeRefresh.document());
  await runtime.restore(refreshed.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
});

it("publishes only one concurrent refresh of the same report", async () => {
  const {runtime, host} = await fixture();
  host.hold = true;
  const first = runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  const second = runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  await vi.waitFor(() => expect(host.releases).toHaveLength(2));
  let publications = 0; runtime.subscribe(() => publications++);
  host.hold = false; host.releases.forEach(release => release());
  expect((await first).status).toBe("committed");
  expect(await second).toMatchObject({status: "rejected", code: "stale"});
  expect(publications).toBe(1); expect(host.calls).toBe(3);
});

it("completes independent concurrent refreshes without overwriting either result", async () => {
  const {runtime, host} = await fixture();
  expect((await runtime.execute({...create, name: "Other", anchor: {row: 6, col: 0},
    source: {kind: "existing", sourceId: "pivot-source-1"}})).status).toBe("committed");
  const revisions = ["pivot-1", "pivot-2"].map(id => runtime.read().state.calculation.pivots[id].resultRevision);
  const calls = host.calls;
  host.hold = true;
  const first = runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  const second = runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-2"]});
  await vi.waitFor(() => expect(host.releases).toHaveLength(2));
  host.hold = false; host.releases.forEach(release => release());
  expect((await first).status).toBe("committed"); expect((await second).status).toBe("committed");
  expect(host.calls).toBe(calls + 2);
  expect(["pivot-1", "pivot-2"].map(id => runtime.read().state.calculation.pivots[id].resultRevision)).toEqual(revisions.map(value => value + 1));
  expect(WorkbookRuntime.fromDocument(runtime.snapshot().document(), {}, () => {}).status).toBe("loaded");
});

it.each(["rename", "move", "delete"] as const)("preserves a report %s made during refresh", async operation => {
  const {runtime, host} = await fixture();
  host.hold = true;
  const pending = runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  await vi.waitFor(() => expect(host.releases).toHaveLength(1));
  const command: WorkbookCommand = operation === "rename" ? {kind: "pivot.rename", pivotId: "pivot-1", name: "Renamed"}
    : operation === "move" ? {kind: "pivot.setPlacements", updates: [{pivotId: "pivot-1", sheetId: "sheet-2", anchor: {row: 5, col: 2}}]}
    : {kind: "pivot.delete", pivotIds: ["pivot-1"]};
  expect((await runtime.execute(command)).status).toBe("committed");
  const afterEdit = runtime.snapshot();
  host.hold = false; host.releases[0]();
  expect((await pending).status).toBe(operation === "delete" ? "rejected" : "committed");
  if (operation === "delete") expect(runtime.snapshot()).toBe(afterEdit);
  else expect(runtime.snapshot().document().pivotTables["pivot-1"]).toEqual(afterEdit.document().pivotTables["pivot-1"]);
  expect(WorkbookRuntime.fromDocument(runtime.snapshot().document(), {}, () => {}).status).toBe("loaded");
});


it("gives each Pivot calculation its own allowance, so a restarted refresh near the limit still commits and reloads", async () => {
  const {runtime, host} = await fixture();
  host.hold = true; host.consumeBudget = true;
  const pending = runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  await vi.waitFor(() => expect(host.releases).toHaveLength(1));
  expect((await runtime.execute({kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false})).status).toBe("committed");
  host.hold = false; host.releases[0]();
  expect((await pending).status).toBe("committed"); expect(host.calls).toBe(2);
  expect(WorkbookRuntime.fromDocument(runtime.snapshot().document(), {}, () => {}).status).toBe("loaded");
});

// Single-computation resource: one Pivot calculation's own maxMaterializedCells allowance, shared by the executor's
// allocation and the projection of its result.
it("rejects a refresh when the executor's allocation plus the result's projection exceed the allowance of that one calculation", async () => {
  const {runtime, host, executor} = await fixture();
  const load = () => {
    const loaded = WorkbookRuntime.fromDocument(runtime.snapshot().document(), {pivotComputationExecutor: executor, calculationLimits: {maxMaterializedCells: 200}}, () => {});
    if (loaded.status !== "loaded") throw new Error(loaded.status);
    return loaded.runtime;
  };
  // Control: with an honest executor the same allowance admits the refresh.
  host.calls = 0;
  expect((await load().execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]})).status).toBe("committed");
  expect(host.calls).toBe(1);
  const limited = load(), before = limited.snapshot();
  host.calls = 0; host.hold = true; host.headroom = 1;
  const pending = limited.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  await vi.waitFor(() => expect(host.releases).toHaveLength(1));
  host.hold = false; host.releases[0]();
  expect(await pending).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(host.calls).toBe(1);
  expect(limited.snapshot()).toBe(before);
});

it.each(["definition", "slicer", "duplicate", "creation", "batch"])("re-prepares %s after calculation-only publication", async kind => {
  const {runtime, host} = await fixture();
  await runtime.execute({kind: "slicer.create", definition: {sheetId: "sheet-1", name: "Amounts", zIndex: 0,
    anchor: {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 200, height: 100},
    slicer: {sourceId: "pivot-source-1", fieldId: "amount", pivotTableIds: ["pivot-1"]}}});
  const command: WorkbookCommand = kind === "definition"
    ? {kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-1", definition: {...definition, rowFieldIds: ["amount"]}}]}
    : kind === "slicer" ? {kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 3}]}
    : kind === "duplicate" ? {kind: "sheet.duplicate", sheetId: "sheet-2", beforeSheetId: null}
    : kind === "creation" ? {...create, name: "Second", anchor: {row: 8, col: 0}}
    : {kind: "workbook.batch", commands: [{kind: "pivot.refresh", pivotIds: ["pivot-1"]},
      {kind: "cells.write", sheetId: "sheet-1", expectedRevision: runtime.snapshot().revision,
        writes: [{row: 8, col: 0, input: "Batch edit"}]}]};
  host.hold = true;
  const ticket = runtime.submit(command);
  await vi.waitFor(() => expect(host.releases).toHaveLength(1));
  await runtime.execute({kind: "workbook.recalculate", mode: "all"});
  const before = runtime.snapshot(), calls = host.calls;
  host.hold = false; host.releases[0]();
  const outcome = await ticket.result;
  expect(outcome.status).toBe("committed");
  if (outcome.status !== "committed") throw Error(outcome.status);
  expect(outcome.commit.before).toBe(before);
  expect(outcome.commit.origin).toEqual({kind: "command", identity: ticket.identity});
  expect(host.calls).toBe(calls);
  const after = runtime.snapshot().document();
  expect(WorkbookRuntime.fromDocument(JSON.parse(JSON.stringify(after)), {}, () => {}).status).toBe("loaded");
  await runtime.restore(outcome.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(outcome.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  if (kind === "definition") expect(runtime.snapshot().pivotEditor("pivot-1")?.report.definition.rowFieldIds).toEqual(["amount"]);
  if (kind === "creation") expect(runtime.snapshot().pivotReports()).toHaveLength(before.pivotReports().length + 1);
  if (kind === "duplicate") expect(runtime.snapshot().sheets).toHaveLength(before.sheets.length + 1);
  if (kind === "batch") expect(runtime.snapshot().cell("sheet-1", {row: 8, col: 0})?.input).toBe("Batch edit");
  if (kind === "slicer") expect(runtime.snapshot().cells("sheet-2", {start: {row: 0, col: 0}, end: {row: 4, col: 4}}).map(entry => entry.cell.value)).toContainEqual({kind: "number", value: 3});
  runtime.dispose();
});

it("does not validate an originally future batch revision by retrying at that revision", async () => {
  const {runtime, host} = await fixture();
  const future = runtime.snapshot().revision + 1;
  host.hold = true;
  const pending = runtime.execute({kind: "workbook.batch", commands: [{kind: "pivot.refresh", pivotIds: ["pivot-1"]},
    {kind: "cells.write", expectedRevision: future, sheetId: "sheet-1", writes: [{row: 8, col: 0, input: "Invalid"}]}]});
  await vi.waitFor(() => expect(host.releases).toHaveLength(1));
  await runtime.execute({kind: "workbook.recalculate", mode: "all"});
  const before = runtime.snapshot(); expect(before.revision).toBe(future);
  host.hold = false; host.releases[0]();
  expect(await pending).toMatchObject({status: "rejected", code: "staleRevision"});
  expect(runtime.snapshot()).toBe(before);
  runtime.dispose();
});

it("does not refresh the same owner twice when the older refresh belongs to a batch", async () => {
  const {runtime, host} = await fixture();
  host.hold = true;
  const batch = runtime.execute({kind: "workbook.batch", commands: [{kind: "pivot.refresh", pivotIds: ["pivot-1"]}]});
  const refresh = runtime.execute({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  await vi.waitFor(() => expect(host.releases).toHaveLength(2));
  host.hold = false; host.releases[1](); expect((await refresh).status).toBe("committed");
  const before = runtime.snapshot(); host.releases[0]();
  expect(await batch).toMatchObject({status: "rejected", code: "stale"});
  expect(runtime.snapshot()).toBe(before);
  runtime.dispose();
});


it("preserves ordinary validation for an invalid later batch member during re-preparation", async () => {
  const {runtime, host} = await fixture();
  host.hold = true;
  const pending = runtime.execute({kind: "workbook.batch", commands: [{kind: "pivot.refresh", pivotIds: ["pivot-1"]}, null]} as unknown as WorkbookCommand);
  await vi.waitFor(() => expect(host.releases).toHaveLength(1));
  await runtime.execute({kind: "workbook.recalculate", mode: "all"});
  const before = runtime.snapshot(); host.hold = false; host.releases[0]();
  expect(await pending).toMatchObject({status: "rejected", code: "invalidCommand"});
  expect(runtime.snapshot()).toBe(before);
  runtime.dispose();
});
