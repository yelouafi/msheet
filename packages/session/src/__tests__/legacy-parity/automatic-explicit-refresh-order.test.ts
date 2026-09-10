import {expect, it, vi} from "vitest";
import {synchronousPivotComputationExecutor, type ComputePivotResultInput, type PivotComputationExecutor, type PivotComputationOutput} from "@msheet/pivot";
import {createWorkbookSession} from "../../workbook-session";
import type {WorkbookCommand} from "@msheet/workbook-runtime";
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
  const {state, executor} = host(), session = createWorkbookSession({rows: 40, cols: 12, pivotComputationExecutor: executor}, () => {});
  const commit = async (command: WorkbookCommand) => {const result = await session.execute(command); expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});};
  await commit({kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["East", "20"], ["West", "30"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  const source = {kind: "range" as const, sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "sales"], refreshPolicy: "manual" as const};
  const definition = {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: "sales", caption: "Sum of Sales", summarizeBy: "sum" as const}]};
  await commit({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 8, col: 0}, source, definition});
  const sourceId = session.snapshot().workbook.pivotReports()[0].sourceId;
  return {session, state, commit, source, sourceId, definition};
}
it.each(["raw", "revision-guarded"] as const)("keeps %s explicit Refresh behind the original atomic foreground source edit", async kind => {
  const f = await fixture();
  await f.commit({kind: "pivot.setSources", updates: [{sourceId: f.sourceId, source: {...f.source, refreshPolicy: "onSourceChange"}}]});
  await f.session.clearHistory(); await f.session.selectCell(sheetId, {row: 1, col: 1});
  const before = f.session.snapshot().workbook;
  f.session.beginEdit(); f.session.setEditInput("25"); f.state.hold = true;
  const edit = f.session.commitEdit(); await vi.waitFor(() => expect(f.state.entries).toHaveLength(1));
  const refresh = kind === "raw" ? f.session.execute({kind: "pivot.refresh", pivotIds: [pivotId]})
    : f.session.execute({kind: "session.refreshPivot", pivotId, sheetId, expectedRevision: before.revision});
  await Promise.resolve(); await Promise.resolve();
  expect(f.state.entries).toHaveLength(1); expect(f.session.snapshot().workbook).toBe(before);
  expect(f.state.entries[0].canceled).toBe(false); expect(f.session.snapshot().editing?.input).toBe("25");
  await f.state.entries[0].finish(); expect(await edit).toMatchObject({status: "committed"});
  const afterEdit = f.session.snapshot().workbook;
  let completion = refresh;
  if (kind === "revision-guarded") {
    expect(await refresh).toMatchObject({status: "rejected", code: "staleRevision"});
    expect(f.state.entries).toHaveLength(1);
    completion = f.session.execute({kind: "session.refreshPivot", pivotId, sheetId, expectedRevision: afterEdit.revision});
  }
  await vi.waitFor(() => expect(f.state.entries).toHaveLength(2));
  expect(f.state.entries[1].input.records[0].sales).toEqual({kind: "number", value: 25});
  expect(f.session.snapshot().editing).toBeNull(); expect(afterEdit.cell(sheetId, {row: 1, col: 1})?.input).toBe("25");
  await f.state.entries[1].finish(); expect((await completion).status).toBe("committed");
  const after = f.session.snapshot().workbook;
  expect(after.document().results.pivots[pivotId].result.cells.find(cell => cell.role === "grandTotal")?.value).toEqual({kind: "number", value: 55});
  expect(f.session.snapshot().history.undoDepth).toBe(2);
  await f.session.undo(); expect(f.session.snapshot().workbook.document()).toEqual(afterEdit.document());
  await f.session.undo(); expect(f.session.snapshot().workbook.document()).toEqual(before.document());
  await f.session.redo(); await f.session.redo(); expect(f.session.snapshot().workbook.document()).toEqual(after.document());
  f.session.dispose();
});
