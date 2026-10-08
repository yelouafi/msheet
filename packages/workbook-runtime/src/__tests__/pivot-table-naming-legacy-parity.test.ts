import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1", pivotId = "pivot-1", sourceId = "pivot-source-1";
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const outcome = await runtime.execute(command); expect(outcome.status, JSON.stringify(outcome)).toBe("committed"); if (outcome.status !== "committed") throw Error("Expected commit"); return outcome;
}
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["North", "10"], ["South", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))}); return runtime;
}
function reload(runtime: WorkbookRuntime) {
  const saved = JSON.parse(JSON.stringify(runtime.snapshot().document())), loaded = loadWorkbookRuntime(saved, {}, () => {}); expect(loaded.status).toBe("loaded"); if (loaded.status === "loaded") {try {expect(loaded.runtime.snapshot().document()).toEqual(saved);} finally {loaded.runtime.dispose();}}
}
it("keeps the original table source and column identities through movement and guarded deletion", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    await commit(runtime, {kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}, name: "SalesData", hasHeaders: true});
    const table = runtime.snapshot().tables["table-1"], tableId = table.id, fields = table.columns.map(column => column.id);
    await commit(runtime, {kind: "pivot.create", name: "Sales Pivot", sheetId: "sheet-2", anchor: {row: 5, col: 0}, source: {kind: "table", tableId},
      definition: {rowFieldIds: [fields[0]], columnFieldIds: [], filters: [], measures: [{id: "table-sales-sum", sourceFieldId: fields[1], caption: "Sum of Sales", summarizeBy: "sum"}]}});
    const originalSource = {id: sourceId, kind: "table", refreshPolicy: "manual", revision: 1, tableId}; expect(runtime.snapshot().document().pivotSources[sourceId]).toEqual(originalSource);
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1});
    expect(runtime.snapshot().document().pivotSources[sourceId]).toEqual({...originalSource, revision: 2});
    expect(runtime.snapshot().tables["table-1"].range).toEqual({start: {row: 1, col: 0}, end: {row: 3, col: 1}});
    await commit(runtime, {kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "insert", index: 0, count: 1});
    expect(runtime.snapshot().tables["table-1"]).toMatchObject({id: tableId, range: {start: {row: 1, col: 1}, end: {row: 3, col: 2}}, columns: fields.map(id => ({id}))});
    expect(runtime.snapshot().document().pivotSources[sourceId]).toEqual({...originalSource, revision: 3});
    expect(runtime.snapshot().pivotEditor(pivotId)?.retained).toMatchObject({sourceRevision: 1, resultRevision: 1, sourceChanged: true}); reload(runtime);
    await commit(runtime, {kind: "pivot.refresh", pivotIds: [pivotId]}); expect(runtime.snapshot().cell("sheet-2", {row: 8, col: 1})?.value).toEqual({kind: "number", value: 30});
    expect(runtime.snapshot().pivotEditor(pivotId)?.retained).toMatchObject({sourceRevision: 3, resultRevision: 2, sourceChanged: false});
    for (const [axis, index, count] of [["row", 1, 3], ["column", 1, 2], ["column", 2, 1]] as const) {
      const before = runtime.snapshot(); expect((await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis, operation: "delete", index, count})).status).toBe("rejected"); expect(runtime.snapshot()).toBe(before);
    }
    expect(runtime.snapshot().tables["table-1"].id).toBe(tableId); expect(runtime.snapshot().document().pivotSources[sourceId]).toBeDefined(); expect(runtime.snapshot().cell("sheet-2", {row: 8, col: 1})?.value).toEqual({kind: "number", value: 30}); reload(runtime);
  } finally {runtime.dispose();}
});
it("preserves the original case-insensitive naming conflict and guarded report-source deletion", async () => {
  const runtime = await fixture(), region = "sales-source:field:1", sales = "sales-source:field:2";
  const definition = {rowFieldIds: [region], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: sales, caption: "Sum of Sales", summarizeBy: "sum" as const}]};
  try {
    await commit(runtime, {kind: "pivot.create", name: "Sales Analysis", sheetId, anchor: {row: 5, col: 0}, source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: [region, sales]}, definition});
    const before = runtime.snapshot(); expect(await runtime.execute({kind: "pivot.create", name: "sales analysis", sheetId, anchor: {row: 10, col: 0}, source: {kind: "existing", sourceId}, definition})).toMatchObject({status: "rejected", code: "pivotNameConflict"}); expect(runtime.snapshot()).toBe(before);
    await commit(runtime, {kind: "pivot.rename", pivotId, name: "Regional Sales"});
    expect(runtime.snapshot().pivotReports()).toMatchObject([{id: pivotId, name: "Regional Sales"}]); expect(runtime.snapshot().pivotEditor(pivotId)?.report.name).toBe("Regional Sales"); reload(runtime);
    const renamed = runtime.snapshot(); expect((await runtime.execute({kind: "pivot.deleteSources", sourceIds: [sourceId]})).status).toBe("rejected"); expect(runtime.snapshot()).toBe(renamed);
    const deleted = await commit(runtime, {kind: "pivot.delete", pivotIds: [pivotId]}); expect(runtime.snapshot().pivotEditor(pivotId)).toBeNull(); expect(runtime.snapshot().document().results.pivots[pivotId]).toBeUndefined();
    const sourceDeleted = await commit(runtime, {kind: "pivot.deleteSources", sourceIds: [sourceId]}); expect(runtime.snapshot().document().pivotSources[sourceId]).toBeUndefined(); reload(runtime);
    expect((await runtime.restore(sourceDeleted.commit.history, "undo")).status).toBe("committed"); expect((await runtime.restore(deleted.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(renamed.document());
  } finally {runtime.dispose();}
});
