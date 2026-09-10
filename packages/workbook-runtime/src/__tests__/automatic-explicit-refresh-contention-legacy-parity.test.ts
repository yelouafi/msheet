import {expect, it, vi} from "vitest";
import {synchronousPivotComputationExecutor, type ComputePivotResultInput, type PivotComputationExecutor, type PivotComputationOutput} from "@msheet/pivot";
import {createWorkbookRuntime, type WorkbookCommand, type WorkbookSnapshot} from "../index";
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
it("preserves the pending source edit when an explicit refresh publishes first", async () => {
  const f = await fixture();
  await f.commit({kind: "pivot.setSources", updates: [{sourceId: f.sourceId, source: {...f.source, refreshPolicy: "onSourceChange"}}]});
  const before = f.runtime.snapshot(); f.state.hold = true;
  const edit = f.runtime.submit({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "25"}]}); await wait(f.state, 1);
  const refresh = f.runtime.submit({kind: "pivot.refresh", pivotIds: [pivotId]}); await wait(f.state, 2);
  expect(f.state.entries[0].input.records[0].sales).toEqual({kind: "number", value: 25});
  expect(f.state.entries[1].input.records[0].sales).toEqual({kind: "number", value: 20});
  await f.state.entries[1].finish(); const refreshed = await refresh.result; expect(refreshed.status).toBe("committed");
  await wait(f.state, 3); expect(f.state.entries[0].canceled).toBe(true);
  const afterRefresh = f.runtime.snapshot(); expect(afterRefresh.cell(sheetId, {row: 1, col: 1})?.input).toBe("20"); expect(total(afterRefresh)).toBe(50);
  await f.state.entries[0].finish(); await Promise.resolve(); expect(f.runtime.snapshot()).toBe(afterRefresh);
  expect(f.state.entries[2].input.records[0].sales).toEqual({kind: "number", value: 25});
  await f.state.entries[2].finish(); const edited = await edit.result; expect(edited.status).toBe("committed");
  const after = f.runtime.snapshot(); expect(after.cell(sheetId, {row: 1, col: 1})?.input).toBe("25"); expect(total(after)).toBe(55);
  expect(after.document().pivotSources[f.sourceId].revision).toBe(before.document().pivotSources[f.sourceId].revision + 1);
  expect(after.document().results.pivots[pivotId].resultRevision).toBe(before.document().results.pivots[pivotId].resultRevision + 2);
  if (edited.status !== "committed" || refreshed.status !== "committed") throw Error("Expected commits");
  expect(edited.commit.before).toBe(afterRefresh); expect(edited.commit.origin).toEqual({kind: "command", identity: edit.identity});
  expect(refreshed.commit.origin).toEqual({kind: "command", identity: refresh.identity});
  await f.runtime.restore(edited.commit.history, "undo"); expect(f.runtime.snapshot().document()).toEqual(afterRefresh.document());
  await f.runtime.restore(refreshed.commit.history, "undo"); expect(f.runtime.snapshot().document()).toEqual(before.document());
  await f.runtime.restore(refreshed.commit.history, "redo"); await f.runtime.restore(edited.commit.history, "redo");
  expect(f.runtime.snapshot().document()).toEqual(after.document()); f.runtime.dispose();
});
it("rejects an older explicit refresh when the atomic source edit publishes first", async () => {
  const f = await fixture();
  await f.commit({kind: "pivot.setSources", updates: [{sourceId: f.sourceId, source: {...f.source, refreshPolicy: "onSourceChange"}}]});
  const before = f.runtime.snapshot(); f.state.hold = true;
  const edit = f.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "25"}]}); await wait(f.state, 1);
  const refresh = f.runtime.execute({kind: "pivot.refresh", pivotIds: [pivotId]}); await wait(f.state, 2);
  await f.state.entries[0].finish(); expect((await edit).status).toBe("committed");
  const after = f.runtime.snapshot(); expect(total(after)).toBe(55);
  await f.state.entries[1].finish(); expect(await refresh).toMatchObject({status: "rejected", code: "stale"});
  expect(f.runtime.snapshot()).toBe(after); expect(after.cell(sheetId, {row: 1, col: 1})?.input).toBe("25");
  expect(after.document().results.pivots[pivotId].resultRevision).toBe(before.document().results.pivots[pivotId].resultRevision + 1);
  f.runtime.dispose();
});
