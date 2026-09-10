import {buildDateSerial} from "@msheet/core/temporal";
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
async function fixture(dates = false) {
  const {state, executor} = host(), runtime = createWorkbookRuntime({rows: 40, cols: 12, pivotComputationExecutor: executor}, () => {});
  const commit = async (command: WorkbookCommand) => {const result = await runtime.execute(command); expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});};
  await commit({kind: "cells.write", sheetId, writes: (dates ? [["Date", "Sales"], [String(buildDateSerial(2025, 1, 5)), "20"], [String(buildDateSerial(2025, 3, 15)), "30"]] : [["Region", "Sales"], ["East", "20"], ["West", "30"]]).flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  if (dates) await commit({kind: "cells.format", sheetId, writes: [1, 2].map(row => ({row, col: 0, format: {displayFormat: "yyyy-mm-dd"}}))});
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
it("starts the executor with original date fields before materializing year and month groups", async () => {
  const f = await fixture(true), before = f.runtime.snapshot(); f.state.hold = true;
  const pending = f.runtime.execute({kind: "pivot.setDefinitions", updates: [{pivotId, definition: {...f.definition, dateGroupings: [{fieldId: "region", levels: ["year", "month"]}]}}]});
  await wait(f.state, 1);
  const execution = f.state.entries[0];
  expect(execution.input.definition.rowFieldIds).toEqual(["region"]);
  expect(execution.input.fields.map(field => field.id)).toEqual(["region", "sales"]);
  expect(Object.keys(execution.input.records[0])).not.toContain("region:date-group:year");
  expect(f.runtime.snapshot()).toBe(before);
  const output = await execution.finish();
  expect(output.definition.rowFieldIds).toEqual(["region:date-group:year", "region:date-group:month"]);
  expect(output.sourceMembers.map(member => member.fieldId)).toEqual([
    "region", "region", "sales", "sales", "region:date-group:year", "region:date-group:month", "region:date-group:month",
  ]);
  expect((await pending).status).toBe("committed"); expect(total(f.runtime.snapshot())).toBe(50);
  expect(f.runtime.snapshot().document().results.pivots[pivotId].resultRevision).toBe(before.document().results.pivots[pivotId].resultRevision + 1);
  f.runtime.dispose();
});
it("publishes only one concurrent refresh of the original two shared-source reports", async () => {
  const f = await fixture();
  await f.commit({kind: "pivot.create", name: "Second", sheetId, anchor: {row: 8, col: 5}, source: {kind: "existing", sourceId: f.sourceId}, definition: f.definition});
  const before = f.runtime.snapshot(); f.state.hold = true;
  // The session expands a report Refresh to all reports sharing its source.
  const ids = before.pivotReports().filter(report => report.sourceId === f.sourceId).map(report => report.id);
  const first = f.runtime.execute({kind: "pivot.refresh", pivotIds: ids});
  const second = f.runtime.execute({kind: "pivot.refresh", pivotIds: ids});
  await wait(f.state, 2); let publications = 0; f.runtime.subscribe(() => publications++);
  expect(f.runtime.snapshot()).toBe(before);
  await f.state.entries[0].finish(); expect((await first).status).toBe("committed");
  const published = f.runtime.snapshot();
  await f.state.entries[1].finish(); expect(await second).toMatchObject({status: "rejected", code: "stale"});
  expect(f.runtime.snapshot()).toBe(published); expect(publications).toBe(1); expect(f.state.entries).toHaveLength(2);
  expect(published.document().pivotSources[f.sourceId].revision).toBe(before.document().pivotSources[f.sourceId].revision);
  for (const id of ids) {
    expect(published.document().results.pivots[id].resultRevision).toBe(before.document().results.pivots[id].resultRevision + 1);
    expect(total(published, id)).toBe(50);
  }
  f.runtime.dispose();
});

it("invalidates the original automatic source through D1 formula dependencies before publishing the edit", async () => {
  const f = await fixture();
  await f.commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: "20"}, {row: 1, col: 1, input: "=D1"}]});
  await f.commit({kind: "pivot.refresh", pivotIds: [pivotId]});
  await f.commit({kind: "pivot.setSources", updates: [{sourceId: f.sourceId, source: {...f.source, refreshPolicy: "onSourceChange"}}]});
  const before = f.runtime.snapshot(); f.state.hold = true; let publications = 0; f.runtime.subscribe(() => publications++);
  const pending = f.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: "25"}]});
  await wait(f.state, 1);
  expect(f.runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  expect(f.state.entries[0].input.records[0].sales).toEqual({kind: "number", value: 25});
  await f.state.entries[0].finish(); expect((await pending).status).toBe("committed");
  expect(publications).toBe(1); expect(f.runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 25});
  expect(total(f.runtime.snapshot())).toBe(55);
  expect(f.runtime.snapshot().document().results.pivots[pivotId].resultRevision).toBe(before.document().results.pivots[pivotId].resultRevision + 1);
  f.runtime.dispose();
});
