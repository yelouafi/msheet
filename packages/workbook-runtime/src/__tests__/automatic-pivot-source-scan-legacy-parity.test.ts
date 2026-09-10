import * as sourcePreparation from "../features/pivot-source";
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
it("skips original unrelated automatic-source resolution and defers the affected edit until refresh completes", async () => {
  const f = await fixture();
  await f.commit({kind: "pivot.setSources", updates: [{sourceId: f.sourceId, source: {...f.source, refreshPolicy: "onSourceChange"}}]});
  f.state.hold = true;
  const capture = vi.spyOn(sourcePreparation, "preparePivotSource");
  try {
    await f.commit({kind: "cells.write", sheetId, writes: [{row: 20, col: 10, input: "unrelated"}]});
    expect(f.state.entries).toHaveLength(0); expect(capture).not.toHaveBeenCalled();
    const before = f.runtime.snapshot();
    const pending = f.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "25"}]});
    expect(f.state.entries).toHaveLength(0); expect(f.runtime.snapshot()).toBe(before);
    await wait(f.state, 1); expect(f.runtime.snapshot()).toBe(before);
    expect(capture).toHaveBeenCalledTimes(2);
    await f.state.entries[0].finish(); expect((await pending).status).toBe("committed");
    expect(capture).toHaveBeenCalledTimes(4);
    expect(total(f.runtime.snapshot())).toBe(55);
    expect(f.runtime.snapshot().document().results.pivots[pivotId].resultRevision).toBe(before.document().results.pivots[pivotId].resultRevision + 1);
    capture.mockClear();
    await f.commit({kind: "cells.write", sheetId, writes: [{row: 20, col: 10, input: "still unrelated"}]});
    expect(f.state.entries).toHaveLength(1); expect(capture).not.toHaveBeenCalled();
  } finally {capture.mockRestore(); f.runtime.dispose();}
});
