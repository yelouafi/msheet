import {expect, it, vi} from "vitest";
import {synchronousPivotComputationExecutor, type PivotComputationExecutor} from "@msheet/pivot";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const definition = {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
const select: WorkbookCommand = {kind: "slicer.setSelection", objectId: "object-1", values: [{kind: "number", value: 3}]};
async function fixture() {
  const host = {hold: false, fail: false, calls: 0, canceled: 0, releases: [] as (() => void)[]};
  const executor: PivotComputationExecutor = {execute(input, options) {
    host.calls++;
    if (host.fail) return {result: Promise.reject(new Error("Slicer worker failed.")), cancel() {host.canceled++;}};
    const execution = synchronousPivotComputationExecutor.execute(input, options);
    const gate = host.hold ? new Promise<void>(resolve => host.releases.push(resolve)) : Promise.resolve();
    return {result: Promise.all([execution.result, gate]).then(([output]) => output),
      get allocatedCells() {return execution.allocatedCells;}, cancel() {host.canceled++; execution.cancel();}};
  }};
  const runtime = createWorkbookRuntime({rows: 25, cols: 12, pivotComputationExecutor: executor}, () => {});
  for (const command of [
    {kind: "sheet.create", name: "Reports"},
    {kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "7"}]},
    {kind: "pivot.create", name: "First", sheetId: "sheet-2", anchor: {row: 0, col: 0}, definition,
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"}},
    {kind: "pivot.create", name: "Second", sheetId: "sheet-2", anchor: {row: 8, col: 0}, definition: {...definition, measures: [{...definition.measures[0], summarizeBy: "average"}]}, source: {kind: "existing", sourceId: "pivot-source-1"}},
    {kind: "slicer.create", definition: {sheetId: "sheet-1", name: "Amounts", zIndex: 0,
      anchor: {cell: {row: 0, col: 3}, offsetX: 0, offsetY: 0, width: 200, height: 100},
      slicer: {sourceId: "pivot-source-1", fieldId: "amount", pivotTableIds: ["pivot-1", "pivot-2"]}}},
  ] satisfies WorkbookCommand[]) expect((await runtime.execute(command)).status).toBe("committed");
  return {runtime, host};
}
async function history(runtime: WorkbookRuntime, result: Awaited<ReturnType<WorkbookRuntime["execute"]>>) {
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(result.status);
  const before = result.commit.before.document(), after = runtime.snapshot().document();
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.status);
  expect(loaded.runtime.snapshot().document()).toEqual(after); loaded.runtime.dispose();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
}
function expectSelected(runtime: WorkbookRuntime) {
  expect(runtime.snapshot().document().sheetObjects["object-1"]).toMatchObject({slicer: {selectedMemberKeys: ["number:3"]}});
  for (const row of [0, 8]) expect(runtime.snapshot().cell("sheet-2", {row: row + 1, col: 1})?.value).toEqual({kind: "number", value: 3});
  for (const id of ["pivot-1", "pivot-2"]) expect(runtime.snapshot().document().pivotTables[id].definition.filters).toMatchObject([{kind: "slicerItems", items: [{kind: "number", value: 3}]}]);
}
it("publishes the slicer selection and both connected results only after every worker finishes", async () => {
  const {runtime, host} = await fixture(), before = runtime.snapshot();
  let publications = 0; runtime.subscribe(() => publications++); host.hold = true;
  const pending = runtime.execute(select);
  await vi.waitFor(() => expect(host.releases).toHaveLength(1));
  expect(runtime.snapshot()).toBe(before); host.releases[0]();
  await vi.waitFor(() => expect(host.releases).toHaveLength(2));
  expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  host.hold = false; host.releases[1](); const result = await pending;
  expect(result.status).toBe("committed"); expect(publications).toBe(1); expectSelected(runtime);
  await history(runtime, result); runtime.dispose();
});
it("returns worker failure without publishing slicer filters or partial report results", async () => {
  const {runtime, host} = await fixture(), before = runtime.snapshot();
  let publications = 0; runtime.subscribe(() => publications++); host.fail = true;
  expect(await runtime.execute(select)).toMatchObject({status: "rejected", code: "computation", message: "Slicer worker failed.", pivotTableId: "pivot-1", sourceId: "pivot-source-1"});
  expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  host.fail = false; await history(runtime, await runtime.execute(select)); expectSelected(runtime); runtime.dispose();
});
it("cancels a partially computed slicer batch and ignores its late worker result", async () => {
  const {runtime, host} = await fixture(), before = runtime.snapshot(); host.hold = true;
  const submission = runtime.submit(select), pending = submission.result;
  await vi.waitFor(() => expect(host.releases).toHaveLength(1)); host.releases[0]();
  await vi.waitFor(() => expect(host.releases).toHaveLength(2));
  expect(submission.cancel()).toBe(true);
  expect(await pending).toMatchObject({status: "rejected", code: "canceled"}); expect(host.canceled).toBe(1); expect(submission.cancel()).toBe(false);
  host.hold = false; host.releases[1](); await Promise.resolve(); await Promise.resolve();
  expect(runtime.snapshot()).toBe(before); runtime.dispose();
});
it.each(["delete", "connections", "definition"] as const)("rejects a pending selection after its %s changes", async kind => {
  const {runtime, host} = await fixture(); host.hold = true;
  const pending = runtime.execute(select);
  await vi.waitFor(() => expect(host.releases).toHaveLength(1)); host.hold = false;
  const command: WorkbookCommand = kind === "delete" ? {kind: "slicer.delete", objectIds: ["object-1"]}
    : kind === "connections" ? {kind: "slicer.setConnections", objectId: "object-1", pivotIds: ["pivot-2"]}
    : {kind: "pivot.setDefinitions", updates: [{pivotId: "pivot-2", definition: {...definition, grandTotalMode: "off"}}]};
  expect((await runtime.execute(command)).status).toBe("committed");
  const before = runtime.snapshot(); host.releases[0]();
  expect(await pending).toMatchObject({status: "rejected", code: "stale"}); expect(runtime.snapshot()).toBe(before);
  for (const id of ["pivot-1", "pivot-2"]) expect(before.document().pivotTables[id].definition.filters).toEqual([]);
  runtime.dispose();
});
it("preserves live source edits while completing selection on the published manual captures", async () => {
  const {runtime, host} = await fixture(), captures = runtime.snapshot().document().results.pivots;
  host.hold = true; const pending = runtime.execute(select);
  await vi.waitFor(() => expect(host.releases).toHaveLength(1));
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "33"}]})).status).toBe("committed");
  const before = runtime.snapshot(); host.hold = false; host.releases[0](); const result = await pending;
  expectSelected(runtime);
  expect(runtime.snapshot().cell("sheet-1", {row: 1, col: 0})?.input).toBe("33");
  for (const id of ["pivot-1", "pivot-2"]) expect(runtime.snapshot().document().results.pivots[id].sourceSnapshot).toEqual(captures[id].sourceSnapshot);
  if (result.status !== "committed") throw Error(result.status);
  expect(result.commit.before).toBe(before); await history(runtime, result); runtime.dispose();
});
it.each(["connections", "delete"] as const)("retains manual captures when a selected slicer's %s changes", async kind => {
  const {runtime} = await fixture(); await runtime.execute(select);
  const captures = runtime.snapshot().document().results.pivots;
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "33"}]});
  await history(runtime, await runtime.execute(kind === "delete" ? {kind: "slicer.delete", objectIds: ["object-1"]}
    : {kind: "slicer.setConnections", objectId: "object-1", pivotIds: ["pivot-2"]}));
  for (const id of ["pivot-1", "pivot-2"]) expect(runtime.snapshot().document().results.pivots[id].sourceSnapshot).toEqual(captures[id].sourceSnapshot);
  expect(runtime.snapshot().cell("sheet-2", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 10});
  expect(runtime.snapshot().cell("sheet-2", {row: 9, col: 1})?.value).toEqual({kind: "number", value: kind === "delete" ? 5 : 3});
  runtime.dispose();
});

it("removes filters with a slicer's host sheet while preserving surviving manual captures", async () => {
  const {runtime} = await fixture(); await runtime.execute(select);
  await runtime.execute({kind: "sheet.create", name: "Slicers"});
  const object = runtime.snapshot().object("object-1");
  if (object?.kind !== "slicer") throw Error("Missing slicer");
  await runtime.execute({kind: "slicer.setPresentation", objectId: object.id, definition: {sheetId: "sheet-3", name: object.name,
    zIndex: object.zIndex, anchor: object.anchor, presentation: "list"}});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 0, input: "33"}]});
  const captures = runtime.snapshot().document().results.pivots;
  await history(runtime, await runtime.execute({kind: "sheet.delete", sheetId: "sheet-3"}));
  expect(runtime.snapshot().object("object-1")).toBeUndefined();
  for (const id of ["pivot-1", "pivot-2"]) {
    expect(runtime.snapshot().document().pivotTables[id].definition.filters).toEqual([]);
    expect(runtime.snapshot().document().results.pivots[id].sourceSnapshot).toEqual(captures[id].sourceSnapshot);
  }
  expect(runtime.snapshot().cell("sheet-2", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 10});
  expect(runtime.snapshot().cell("sheet-2", {row: 9, col: 1})?.value).toEqual({kind: "number", value: 5});
  runtime.dispose();
});
