import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1", pivotId = "pivot-1", sourceId = "pivot-source-1", region = "sales-source:field:1", sales = "sales-source:field:2";
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const outcome = await runtime.execute(command); expect(outcome.status, JSON.stringify(outcome)).toBe("committed"); if (outcome.status !== "committed") throw Error("Expected commit"); return outcome;
}
const splice = (axis: "row" | "column", operation: "insert" | "delete", index: number, count = 1): WorkbookCommand => ({kind: "sheet.spliceAxis", sheetId, axis, operation, index, count});
async function fixture(col = 0, separate = false) {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["North", "10"], ["South", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  if (separate) await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
  else await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 10, col: 3, input: "=B9"}]});
  await commit(runtime, {kind: "pivot.create", name: "Sales Pivot", sheetId: separate ? "sheet-2" : sheetId, anchor: {row: 5, col}, source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: [region, sales]},
    definition: {rowFieldIds: [region], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: sales, caption: "Sum of Sales", summarizeBy: "sum"}]}}); return runtime;
}
function total(runtime: WorkbookRuntime) {return runtime.snapshot().document().results.pivots[pivotId].result.cells.find(cell => cell.role === "grandTotal")?.value;}
function reload(runtime: WorkbookRuntime) {
  const saved = JSON.parse(JSON.stringify(runtime.snapshot().document())), loaded = loadWorkbookRuntime(saved, {}, () => {}); expect(loaded.status).toBe("loaded"); if (loaded.status === "loaded") {try {expect(loaded.runtime.snapshot().document()).toEqual(saved);} finally {loaded.runtime.dispose();}}
}
it("moves the original report, range source and dependent formula through safe row and column edits", async () => {
  const runtime = await fixture();
  try {
    const before = runtime.snapshot(), inserted = await commit(runtime, splice("row", "insert", 0)), after = runtime.snapshot();
    expect(after.document().pivotSources[sourceId]).toMatchObject({range: {start: {row: 1, col: 0}, end: {row: 3, col: 1}}, fieldIds: [region, sales]});
    expect(after.pivotEditor(pivotId)).toMatchObject({report: {anchor: {row: 6, col: 0}}, retained: {resultRevision: 1, range: {start: {row: 6, col: 0}, end: {row: 9, col: 1}}}});
    expect(after.cell(sheetId, {row: 6, col: 0})?.value).toBe("Region"); expect(after.cell(sheetId, {row: 9, col: 1})?.value).toEqual({kind: "number", value: 30});
    expect(after.cell(sheetId, {row: 11, col: 3})).toMatchObject({input: "=B10", value: {kind: "number", value: 30}});
    expect((await runtime.restore(inserted.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(inserted.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after.document()); reload(runtime);
    await commit(runtime, splice("row", "delete", 0)); expect(runtime.snapshot().pivotEditor(pivotId)?.report.anchor).toEqual({row: 5, col: 0});
    expect(runtime.snapshot().cell(sheetId, {row: 10, col: 3})).toMatchObject({input: "=B9", value: {kind: "number", value: 30}});
    expect(runtime.snapshot().document().pivotSources[sourceId]).toMatchObject({range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}});
    await commit(runtime, splice("row", "insert", 5)); expect(runtime.snapshot().pivotEditor(pivotId)?.report.anchor).toEqual({row: 6, col: 0});
    await commit(runtime, splice("row", "delete", 5)); expect(runtime.snapshot().pivotEditor(pivotId)?.report.anchor).toEqual({row: 5, col: 0});
  } finally {runtime.dispose();}
  const columns = await fixture(4);
  try {
    await commit(columns, splice("column", "insert", 1));
    expect(columns.snapshot().document().pivotSources[sourceId]).toMatchObject({range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, fieldIds: [region, "pivot-field-1", sales]});
    expect(columns.snapshot().pivotEditor(pivotId)).toMatchObject({report: {anchor: {row: 5, col: 5}}, retained: {resultRevision: 1, range: {start: {row: 5, col: 5}, end: {row: 8, col: 6}}}});
    expect(columns.snapshot().cell(sheetId, {row: 5, col: 5})?.value).toBe("Region"); reload(columns);
    await commit(columns, splice("column", "delete", 1));
    expect(columns.snapshot().document().pivotSources[sourceId]).toMatchObject({range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: [region, sales]});
    expect(columns.snapshot().pivotEditor(pivotId)?.report.anchor).toEqual({row: 5, col: 4}); reload(columns);
  } finally {columns.dispose();}
});
it("rejects the original structural splits, report deletion and true hard-limit movement atomically", async () => {
  const runtime = await fixture();
  try {
    for (const command of [splice("row", "insert", 6), splice("row", "delete", 5), splice("column", "insert", 1), splice("column", "delete", 0)]) {
      const before = runtime.snapshot(); expect((await runtime.execute(command)).status).toBe("rejected"); expect(runtime.snapshot()).toBe(before);
    }
    expect(runtime.snapshot().pivotEditor(pivotId)).toMatchObject({report: {anchor: {row: 5, col: 0}}, retained: {resultRevision: 1, range: {start: {row: 5, col: 0}, end: {row: 8, col: 1}}}});
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 0})?.value).toBe("Region"); expect(total(runtime)).toEqual({kind: "number", value: 30}); expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.input).toBe("North");
    await commit(runtime, {kind: "pivot.setPlacements", updates: [{pivotId, sheetId, anchor: {row: 26, col: 0}}]});
    await commit(runtime, splice("row", "insert", 0));
    expect(runtime.snapshot().sheet(sheetId).rows).toBe(31);
    expect(runtime.snapshot().pivotEditor(pivotId)).toMatchObject({report: {anchor: {row: 27, col: 0}}, retained: {range: {end: {row: 30, col: 1}}}});
    await commit(runtime, {kind: "sheet.ensureGrid", sheetId, rows: 1048576, cols: 10});
    await commit(runtime, {kind: "pivot.setPlacements", updates: [{pivotId, sheetId, anchor: {row: 1048572, col: 0}}]});
    const before = runtime.snapshot(); expect((await runtime.execute(splice("row", "insert", 0))).status).toBe("rejected"); expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().pivotEditor(pivotId)).toMatchObject({report: {anchor: {row: 1048572, col: 0}}, retained: {range: {end: {row: 1048575, col: 1}}}});
  } finally {runtime.dispose();}
});
it("protects the original live source while allowing partial row removal and report-sheet deletion", async () => {
  const runtime = await fixture(0, true);
  try {
    await commit(runtime, {kind: "sheet.rename", sheetId, name: "Source Data"}); await commit(runtime, {kind: "sheet.rename", sheetId: "sheet-2", name: "Pivot Report"});
    expect(runtime.snapshot().pivotEditor(pivotId)).toMatchObject({source: {sheetId}, report: {sheetId: "sheet-2"}}); expect(total(runtime)).toEqual({kind: "number", value: 30});
    for (const command of [splice("row", "delete", 0, 3), splice("column", "delete", 0, 2), splice("column", "delete", 1)]) {
      const before = runtime.snapshot(); expect((await runtime.execute(command)).status).toBe("rejected"); expect(runtime.snapshot()).toBe(before);
    }
    expect(runtime.snapshot().document().pivotSources[sourceId]).toMatchObject({range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: [region, sales]}); expect(runtime.snapshot().cell(sheetId, {row: 2, col: 0})?.input).toBe("South");
    await commit(runtime, splice("row", "delete", 2));
    expect(runtime.snapshot().document().pivotSources[sourceId]).toMatchObject({range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}}); expect(runtime.snapshot().pivotEditor(pivotId)?.retained?.resultRevision).toBe(1); expect(total(runtime)).toEqual({kind: "number", value: 30}); reload(runtime);
    await commit(runtime, {kind: "pivot.refresh", pivotIds: [pivotId]}); expect(total(runtime)).toEqual({kind: "number", value: 10});
    const before = runtime.snapshot(); expect((await runtime.execute({kind: "sheet.delete", sheetId})).status).toBe("rejected"); expect(runtime.snapshot()).toBe(before);
    await commit(runtime, {kind: "sheet.delete", sheetId: "sheet-2"}); expect(runtime.snapshot().pivotEditor(pivotId)).toBeNull(); expect(runtime.snapshot().document().results.pivots[pivotId]).toBeUndefined(); expect(runtime.snapshot().document().pivotSources[sourceId]).toBeDefined(); reload(runtime);
  } finally {runtime.dispose();}
});
