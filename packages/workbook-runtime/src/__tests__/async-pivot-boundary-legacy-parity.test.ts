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
it("owns retained executor output before publishing the original total of 50", async () => {
  const f = await fixture(); f.state.hold = true;
  const pending = f.runtime.execute({kind: "pivot.refresh", pivotIds: [pivotId]}); await wait(f.state, 1);
  const returned = await f.state.entries[0].finish(); expect((await pending).status).toBe("committed");
  const before = f.runtime.snapshot(); expect(total(before)).toBe(50);
  const value = returned.result.cells.find(cell => cell.role === "grandTotal")?.value;
  if (!value || typeof value !== "object" || !("kind" in value) || value.kind !== "number") throw Error("Expected total");
  value.value = 500;
  expect(total(f.runtime.snapshot())).toBe(50); expect(f.runtime.snapshot()).toBe(before);
});
it("isolates source records from mutable executor input and ignores its canceled late output", async () => {
  const f = await fixture(); f.state.hold = true;
  const before = f.runtime.snapshot(), submission = f.runtime.submit({kind: "pivot.refresh", pivotIds: [pivotId]}); await wait(f.state, 1);
  const execution = f.state.entries[0], value = execution.input.records[0].sales;
  if (!value || typeof value !== "object" || !("kind" in value) || value.kind !== "number") throw Error("Expected sales");
  (execution.input.fields[0] as {name: string}).name = "Hostile"; value.value = 200;
  expect(before.document().results.pivots[pivotId].sourceSnapshot).toMatchObject({fields: [{name: "Region"}, {name: "Sales"}], records: [{region: "East", sales: {kind: "number", value: 20}}, {region: "West", sales: {kind: "number", value: 30}}]});
  expect(f.runtime.snapshot()).toBe(before); submission.cancel();
  await execution.finish(); expect(await submission.result).toMatchObject({status: "rejected", code: "canceled"});
  expect(execution.canceled).toBe(true); expect(f.runtime.snapshot()).toBe(before);
});
it("keeps slicer selection and retained results unchanged when its worker fails", async () => {
  const f = await fixture();
  await f.commit({kind: "slicer.create", definition: {sheetId, name: "Region", zIndex: 0, anchor: {cell: {row: 8, col: 5}, offsetX: 0, offsetY: 0, width: 220, height: 280}, slicer: {sourceId: f.sourceId, fieldId: "region", pivotTableIds: [pivotId]}}});
  f.state.hold = true; const before = f.runtime.snapshot();
  const pending = f.runtime.execute({kind: "slicer.setSelection", objectId: "object-1", values: ["East"]}); await wait(f.state, 1);
  f.state.entries[0].reject(Error("Slicer worker failed."));
  expect(await pending).toMatchObject({status: "rejected", code: "computation", pivotTableId: pivotId, sourceId: f.sourceId, message: "Slicer worker failed."});
  expect(f.runtime.snapshot()).toBe(before); expect(before.object("object-1")).toMatchObject({slicer: {pivotTableIds: [pivotId]}});
  expect(total(before)).toBe(50);
});
it("refreshes both shared-source reports in one publication after executor completion", async () => {
  const f = await fixture();
  await f.commit({kind: "pivot.create", name: "Second", sheetId, anchor: {row: 8, col: 5}, source: {kind: "existing", sourceId: f.sourceId}, definition: f.definition});
  await f.commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "25"}]});
  const before = f.runtime.snapshot(), revision = before.document().pivotSources[f.sourceId].revision;
  f.state.hold = true; let publications = 0; f.runtime.subscribe(() => publications++);
  const pending = f.runtime.execute({kind: "pivot.refresh", pivotIds: [pivotId, "pivot-2"]}); await wait(f.state, 1);
  expect(f.runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  await f.state.entries[0].finish(); expect((await pending).status).toBe("committed");
  expect(f.state.entries).toHaveLength(1); expect(publications).toBe(1);
  const after = f.runtime.snapshot(); expect(after.document().pivotSources[f.sourceId].revision).toBe(revision);
  for (const id of [pivotId, "pivot-2"]) {
    expect(total(after, id)).toBe(55);
    expect(after.document().results.pivots[id].resultRevision).toBe(before.document().results.pivots[id].resultRevision + 1);
    expect(after.document().results.pivots[id].sourceRevision).toBe(revision);
  }
});
it("attributes a later batch failure to its report without publishing the earlier completed result", async () => {
  const f = await fixture();
  await f.commit({kind: "pivot.create", name: "Second", sheetId, anchor: {row: 8, col: 5}, source: {...f.source, fieldIds: ["region-2", "sales-2"]},
    definition: {...f.definition, rowFieldIds: ["region-2"], measures: [{...f.definition.measures[0], id: "sales-sum-2", sourceFieldId: "sales-2"}]}});
  const before = f.runtime.snapshot(); f.state.hold = true; let publications = 0; f.runtime.subscribe(() => publications++);
  const pending = f.runtime.execute({kind: "pivot.refresh", pivotIds: [pivotId, "pivot-2"]}); await wait(f.state, 1);
  await f.state.entries[0].finish(); await wait(f.state, 2);
  expect(f.runtime.snapshot()).toBe(before); expect(f.state.entries[1].input.fields[0].id).toBe("region-2");
  f.state.entries[1].reject(Error("Second worker failed."));
  expect(await pending).toMatchObject({status: "rejected", code: "computation", message: "Second worker failed.", pivotTableId: "pivot-2", sourceId: before.document().pivotTables["pivot-2"].sourceId});
  expect(f.runtime.snapshot()).toBe(before); expect(publications).toBe(0);
});
it("cancels definition computation without publishing its late partial result", async () => {
  const f = await fixture(), before = f.runtime.snapshot(); f.state.hold = true;
  const submission = f.runtime.submit({kind: "pivot.setDefinitions", updates: [{pivotId, definition: {...f.definition, grandTotalMode: "off"}}]}); await wait(f.state, 1);
  submission.cancel(); await f.state.entries[0].finish();
  expect(await submission.result).toMatchObject({status: "rejected", code: "canceled"});
  expect(f.state.entries[0].canceled).toBe(true); expect(f.runtime.snapshot()).toBe(before);
});
it("reports executor startup failure while retaining the previous result", async () => {
  const f = await fixture(), before = f.runtime.snapshot(); f.state.startupFailure = true;
  expect(await f.runtime.execute({kind: "pivot.refresh", pivotIds: [pivotId]})).toMatchObject({status: "rejected", code: "computation", pivotTableId: pivotId, sourceId: f.sourceId, message: "Host worker unavailable."});
  expect(f.runtime.snapshot()).toBe(before); expect(total(f.runtime.snapshot())).toBe(50);
});
