import {expect, it, vi} from "vitest";
import {synchronousPivotComputationExecutor, type ComputePivotResultInput, type PivotComputationExecutor, type PivotComputationOutput} from "@msheet/pivot";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookSnapshot} from "../index";
const sheetId = "sheet-1", pivotId = "pivot-1";
function host() {
  const state = {hold: false, startupFailure: false, entries: [] as {input: ComputePivotResultInput; canceled: boolean; finish(): Promise<PivotComputationOutput>; reject(error: unknown): void}[]};
  const executor: PivotComputationExecutor = {execute(input, options) {
    if (state.startupFailure) throw Error("Host worker unavailable.");
    if (!state.hold) return synchronousPivotComputationExecutor.execute(input, options);
    let resolve!: (value: PivotComputationOutput) => void, reject!: (error: unknown) => void, allocatedCells = 0;
    const result = new Promise<PivotComputationOutput>((yes, no) => {resolve = yes; reject = no;});
    const entry = {input, canceled: false, reject, async finish() {
      const execution = synchronousPivotComputationExecutor.execute(input, options), output = await execution.result;
      allocatedCells = execution.allocatedCells!; resolve(output); return output;
    }};
    state.entries.push(entry);
    return {result, cancel() {entry.canceled = true;}, get allocatedCells() {return allocatedCells;}};
  }};
  return {state, executor};
}
async function fixture() {
  const {state, executor} = host(), runtime = createWorkbookRuntime({rows: 40, cols: 12, pivotComputationExecutor: executor}, () => {});
  const commit = async (command: WorkbookCommand) => {const result = await runtime.execute(command); expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});};
  await commit({kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["East", "20"], ["West", "30"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  const source = {kind: "range" as const, sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual" as const};
  const definition = {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum" as const}]};
  await commit({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 8, col: 0}, source, definition});
  const sourceId = runtime.snapshot().pivotReports()[0].sourceId;
  return {runtime, state, commit, source, sourceId, definition};
}
function total(snapshot: WorkbookSnapshot, id = pivotId) {
  const value = snapshot.document().results.pivots[id].result.cells.find(cell => cell.role === "grandTotal")?.value;
  return value && typeof value === "object" && value.kind === "number" ? value.value : null;
}
const wait = (state: ReturnType<typeof host>["state"], count: number) => vi.waitFor(() => expect(state.entries).toHaveLength(count));
it.each(["move", "duplicate", "create", "rename", "delete"] as const)("replans the original automatic source edit after a report %s without waiting for obsolete output", async operation => {
  const f = await fixture();
  if (operation === "delete") await f.commit({kind: "pivot.duplicate", pivotId, name: "Second", sheetId, anchor: {row: 16, col: 0}});
  await f.commit({kind: "pivot.setSources", updates: [{sourceId: f.sourceId, source: {...f.source, refreshPolicy: "onSourceChange"}}]});
  const before = f.runtime.snapshot(); f.state.hold = true;
  const pending = f.runtime.submit({kind: "cells.write", sheetId, expectedRevision: before.revision, writes: [{row: 1, col: 1, input: "25"}]});
  await wait(f.state, 1); const obsolete = f.state.entries[0];
  const change: WorkbookCommand = operation === "move" ? {kind: "pivot.setPlacements", updates: [{pivotId, sheetId, anchor: {row: 16, col: 0}}]}
    : operation === "duplicate" ? {kind: "pivot.duplicate", pivotId, name: "Second", sheetId, anchor: {row: 16, col: 0}}
    : operation === "create" ? {kind: "pivot.create", name: "Second", sheetId, anchor: {row: 16, col: 0}, source: {kind: "existing", sourceId: f.sourceId}, definition: f.definition}
    : operation === "rename" ? {kind: "pivot.rename", pivotId, name: "Renamed PivotTable"}
    : {kind: "pivot.delete", pivotIds: ["pivot-2"]};
  // The intervening command computes normally; keep the obsolete job held.
  f.state.hold = false; await f.commit(change);
  await vi.waitFor(() => expect(obsolete.canceled).toBe(true));
  // Replanning may already have completed synchronously through the host policy.
  const result = await pending.result; expect(result.status).toBe("committed");
  const after = f.runtime.snapshot();
  expect(after.cell(sheetId, {row: 1, col: 1})?.input).toBe("25");
  expect(after.document().pivotSources[f.sourceId].revision).toBe(before.document().pivotSources[f.sourceId].revision + 1);
  for (const report of after.pivotReports()) {expect(total(after, report.id)).toBe(55); expect(after.document().results.pivots[report.id].sourceRevision).toBe(after.document().pivotSources[f.sourceId].revision);}
  expect(after.document().results.pivots[pivotId].resultRevision).toBe(before.document().results.pivots[pivotId].resultRevision + 1);
  if (operation === "move") expect(after.pivotEditor(pivotId)?.report.anchor).toEqual({row: 16, col: 0});
  if (operation === "rename") expect(after.pivotEditor(pivotId)?.report.name).toBe("Renamed PivotTable");
  expect(after.pivotReports()).toHaveLength(operation === "duplicate" || operation === "create" ? 2 : 1);
  await obsolete.finish(); await Promise.resolve(); expect(f.runtime.snapshot()).toBe(after);
  if (result.status !== "committed") throw Error(result.status);
  expect(result.commit.origin).toEqual({kind: "command", identity: pending.identity});
  expect(result.commit.before.cell(sheetId, {row: 1, col: 1})?.input).toBe("20");
  expect((await f.runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(f.runtime.snapshot().document()).toEqual(result.commit.before.document());
  expect((await f.runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(f.runtime.snapshot().document()).toEqual(after.document());
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {});
  expect(loaded.status).toBe("loaded"); if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(after.document()); loaded.runtime.dispose();}
  f.runtime.dispose();
});
it("rejects the pending edit when an intervening input change invalidates its authored base", async () => {
  const f = await fixture();
  await f.commit({kind: "pivot.setSources", updates: [{sourceId: f.sourceId, source: {...f.source, refreshPolicy: "onSourceChange"}}]});
  f.state.hold = true;
  const pending = f.runtime.submit({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "25"}]});
  await wait(f.state, 1); f.state.hold = false;
  await f.commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "99"}]});
  const after = f.runtime.snapshot();
  expect(await pending.result).toMatchObject({status: "rejected", code: "stale"});
  expect(f.state.entries[0].canceled).toBe(true); await f.state.entries[0].finish();
  expect(f.runtime.snapshot()).toBe(after); expect(total(after)).toBe(129); f.runtime.dispose();
});
it("retains source input coordinates when the intervening report move grows the sheet", async () => {
  const f = await fixture();
  await f.commit({kind: "pivot.setSources", updates: [{sourceId: f.sourceId, source: {...f.source, refreshPolicy: "onSourceChange"}}]});
  f.state.hold = true;
  const pending = f.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "25"}]});
  await wait(f.state, 1); f.state.hold = false;
  await f.commit({kind: "pivot.setPlacements", updates: [{pivotId, sheetId, anchor: {row: 39, col: 0}}]});
  expect((await pending).status).toBe("committed");
  expect(f.state.entries[0].canceled).toBe(true); expect(total(f.runtime.snapshot())).toBe(55);
  expect(f.runtime.snapshot().pivotEditor(pivotId)?.report.anchor).toEqual({row: 39, col: 0});
  expect(f.runtime.snapshot().document().sheets[sheetId].gridRows).toBeGreaterThan(40); f.runtime.dispose();
});
it("distinguishes row insertion from harmless grid growth while an empty-cell target is pending", async () => {
  const f = await fixture();
  await f.commit({kind: "pivot.setSources", updates: [{sourceId: f.sourceId, source: {...f.source, refreshPolicy: "onSourceChange"}}]});
  f.state.hold = true;
  const pending = f.runtime.submit({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "25"}, {row: 20, col: 10, input: "Draft"}]});
  await wait(f.state, 1); f.state.hold = false;
  await f.commit({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 15, count: 1});
  const after = f.runtime.snapshot(); expect(await pending.result).toMatchObject({status: "rejected", code: "stale"});
  expect(f.state.entries[0].canceled).toBe(true); await f.state.entries[0].finish();
  expect(f.runtime.snapshot()).toBe(after); expect(total(after)).toBe(50);
  expect(after.cell(sheetId, {row: 20, col: 10})?.input).toBeUndefined(); expect(after.cell(sheetId, {row: 21, col: 10})?.input).toBeUndefined();
  f.runtime.dispose();
});
