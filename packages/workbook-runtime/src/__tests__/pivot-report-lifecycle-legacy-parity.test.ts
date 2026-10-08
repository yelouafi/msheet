import {expect, it, vi} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {loadWorkbookRuntime, type WorkbookCommand} from "../index";
import {readStoredCell} from "../internal/cell-store";
const sheetId = "sheet-1", pivotId = "pivot-1", sourceId = "pivot-source-1";
const region = "sales-source:field:1", sales = "sales-source:field:2";
const definition = () => ({rowFieldIds: [region], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: sales, caption: "Sum of Sales", summarizeBy: "sum" as const}]});
const create = (row = 5, col = 0): Extract<WorkbookCommand, {kind: "pivot.create"}> => ({kind: "pivot.create", name: "PivotTable1", sheetId, anchor: {row, col},
  source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: [region, sales]}, definition: definition()});
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const outcome = await runtime.execute(command); expect(outcome.status, JSON.stringify(outcome)).toBe("committed");
  if (outcome.status !== "committed") throw Error("Expected commit"); return outcome;
}
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["North", "10"], ["South", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  return runtime;
}
const total = (runtime: WorkbookRuntime, id = pivotId) => runtime.read().state.calculation.pivots[id].result.cells.find(cell => cell.role === "grandTotal")?.value;
async function history(runtime: WorkbookRuntime, before: ReturnType<WorkbookRuntime["snapshot"]>, outcome: Awaited<ReturnType<typeof commit>>) {
  const after = runtime.snapshot(), reports = after.pivotReports();
  expect((await runtime.restore(outcome.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before.document());
  expect((await runtime.restore(outcome.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after.document());
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {}); expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error("Expected reload");
  try {expect(loaded.runtime.snapshot().document()).toEqual(after.document()); expect(loaded.runtime.snapshot().pivotReports()).toEqual(reports);}
  finally {loaded.runtime.dispose();}
}
it("creates the original sales report and explicitly refreshes its retained values and revisions", async () => {
  const runtime = await fixture();
  try {
    const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    const cmd = create(), outcome = await commit(runtime, {...cmd, definition: {...cmd.definition, measures: cmd.definition.measures.map(m => ({...m, displayFormat: '"$"#,##0.00'}))}}); stop();
    expect(notify).toHaveBeenCalledOnce();
    expect(runtime.snapshot().document().pivotTables[pivotId]).toMatchObject({id: pivotId, name: "PivotTable1", sheetId, anchor: {row: 5, col: 0}});
    expect(runtime.read().state.calculation.pivots[pivotId]).toMatchObject({resultRevision: 1, sourceRevision: 1, layout: {width: 2, height: 4}});
    expect(runtime.snapshot().pivotReports()[0].range).toEqual({start: {row: 5, col: 0}, end: {row: 8, col: 1}});
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 0})).toMatchObject({input: "", value: "Region"});
    expect(readStoredCell(runtime.read().state.document.sheets[sheetId].cells, 5, 0).present).toBe(false);
    expect(total(runtime)).toEqual({kind: "number", value: 30}); await history(runtime, before, outcome);
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "15"}]});
    expect(total(runtime)).toEqual({kind: "number", value: 30});
    const refreshBefore = runtime.snapshot(), refreshed = await commit(runtime, {kind: "pivot.refresh", pivotIds: [pivotId]});
    expect(runtime.read().state.calculation.pivots[pivotId]).toMatchObject({sourceRevision: 2, resultRevision: 2});
    expect(runtime.snapshot().document().pivotSources[sourceId].revision).toBe(2);
    expect(total(runtime)).toEqual({kind: "number", value: 35}); await history(runtime, refreshBefore, refreshed);
  } finally {runtime.dispose();}
});
it("grows only the original destination at J30 and expands it again for a second measure", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    const before = runtime.snapshot(), outcome = await commit(runtime, create(29, 9));
    expect(runtime.snapshot().pivotReports()[0].range?.end).toEqual({row: 32, col: 10});
    expect(runtime.snapshot().sheets.find(s => s.id === sheetId)).toMatchObject({rows: 33, columns: 11});
    expect(runtime.snapshot().sheets.find(s => s.id === "sheet-2")).toMatchObject({rows: 30, columns: 10});
    await history(runtime, before, outcome);
    const reshapeBefore = runtime.snapshot(), expanded = await commit(runtime, {kind: "pivot.setDefinitions", updates: [{pivotId, definition: {...definition(), measures: [...definition().measures,
      {id: "sales-count", sourceFieldId: sales, caption: "Count of Sales", summarizeBy: "count"}]}}]});
    expect(runtime.snapshot().pivotReports()[0].range?.end).toEqual({row: 32, col: 11});
    expect(runtime.snapshot().sheets.find(s => s.id === sheetId)).toMatchObject({rows: 33, columns: 12});
    expect(runtime.snapshot().sheets.find(s => s.id === "sheet-2")).toMatchObject({rows: 30, columns: 10});
    await history(runtime, reshapeBefore, expanded);
  } finally {runtime.dispose();}
});
