import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readStoredCell } from "../internal/cell-store";
import type { AuthoredCell, CalculatedCell } from "../model/workbook";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";

const sheetId = "sheet-1", tableId = "table-1";
const resize = {kind: "table.resizeColumns" as const, tableId, columns: 3, totalsContentPolicy: "reject" as const};
const value = (runtime: WorkbookRuntime, row: number, col: number) => readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells[sheetId], row, col);
async function fixture() {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {});
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}, {row: 0, col: 1, input: "Product"},
      {row: 1, col: 0, input: "9"}, {row: 2, col: 0, input: "3"}, {row: 0, col: 5, input: "=SUM(Sales[Product])"}]},
    {kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}},
    {kind: "table.setColumnFormula", tableId, columnId: "column_2", formula: "=[@Amount]*2", overridePolicy: "replace"},
  ]})).toMatchObject({status: "committed"});
  return runtime;
}

it("publishes new headers and fields together and never reuses a removed column identity", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "Amount"}, {row: 1, col: 2, input: "=A2*3"}]});
  const before = runtime.read().state;
  const seen: unknown[] = []; runtime.subscribe(() => seen.push(runtime.read().state.document.tables[tableId].columns));
  const result = await runtime.execute(resize);
  expect(result.status).toBe("committed"); if (result.status !== "committed") return;
  const after = runtime.read().state;
  expect(seen).toHaveLength(1);
  expect(after.document.tables[tableId].columns[2]).toEqual({id: "column-1", index: 2, name: "Amount2"});
  expect(after.document.tables[tableId].columns[1]).toBe(before.document.tables[tableId].columns[1]);
  expect(value(runtime, 1, 2)).toMatchObject({value: {value: {value: 27}}});
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
  expect(await runtime.execute(resize)).toMatchObject({status: "unchanged"});
  expect(await runtime.execute({...resize, columns: 2})).toMatchObject({status: "committed"});
  expect(await runtime.execute(resize)).toMatchObject({status: "committed"});
  expect(runtime.read().state.document.tables[tableId].columns[2].id).toBe("column-2");
});

it("preserves released current-row inputs and permanently invalidates removed-column references", async () => {
  const runtime = await fixture();
  expect(await runtime.execute({...resize, columns: 1})).toMatchObject({status: "committed"});
  expect(readStoredCell<AuthoredCell>(runtime.read().state.document.sheets[sheetId].cells, 1, 1)).toMatchObject({value: {content: {formula: "=$A2*2"}}});
  expect(value(runtime, 1, 1)).toMatchObject({value: {value: {value: 18}}});
  expect(readStoredCell<AuthoredCell>(runtime.read().state.document.sheets[sheetId].cells, 0, 5)).toMatchObject({value: {content: {formula: "=SUM(#REF!)"}}});
  expect(await runtime.execute({...resize, columns: 2})).toMatchObject({status: "committed"});
  expect(value(runtime, 0, 5)).toMatchObject({value: {value: {kind: "error", type: "#REF!"}}});
  expect(runtime.read().state.document.tables[tableId].columns[1]).toEqual({id: "column-1", index: 1, name: "Product"});
});

it("enforces totals overwrite policy and rolls back provisional allocations and earlier batch writes", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "table.setTotalsVisible", tableId, visible: true});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 2, input: "99"}]});
  const before = runtime.read().state;
  expect(await runtime.execute(resize)).toMatchObject({status: "rejected"});
  expect(runtime.read().state).toBe(before);
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {...resize, totalsContentPolicy: "replace"}, {kind: "cells.write", sheetId: "missing", writes: [{row: 0, col: 0, input: "x"}]},
  ]})).toMatchObject({status: "rejected"});
  expect(runtime.read().state).toBe(before);
  expect(await runtime.execute({...resize, totalsContentPolicy: "replace"})).toMatchObject({status: "committed"});
  expect(runtime.read().state.document.tables[tableId].columns[2].id).toBe("column-1");
  expect(readStoredCell(runtime.read().state.document.sheets[sheetId].cells, 3, 2)).toEqual({present: false});
});

it("protects manual Pivot field uses and allows unused source columns to leave", async () => {
  const runtime = await fixture();
  await runtime.execute(resize);
  await runtime.execute({kind: "sheet.create", name: "Report"});
  expect(await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0},
    source: {kind: "table", tableId, refreshPolicy: "manual"}, definition: {rowFieldIds: [], columnFieldIds: [], filters: [],
      measures: [{id: "sum", sourceFieldId: "column_2", caption: "Sum", summarizeBy: "sum"}]}})).toMatchObject({status: "committed"});
  expect(await runtime.execute({...resize, columns: 2})).toMatchObject({status: "committed"});
  const before = runtime.read().state;
  expect(await runtime.execute({...resize, columns: 1})).toMatchObject({status: "rejected"});
  expect(runtime.read().state).toBe(before);
});

it("settles automatic Pivot schemas with the new stable fields before one publication", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "sheet.create", name: "Report"});
  expect(await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0},
    source: {kind: "table", tableId, refreshPolicy: "onSourceChange"}, definition: {rowFieldIds: [], columnFieldIds: [], filters: [],
      measures: [{id: "sum", sourceFieldId: "column_2", caption: "Sum", summarizeBy: "sum"}]}})).toMatchObject({status: "committed"});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 2, input: "Tax"}, {row: 1, col: 2, input: "2"}]});
  const before = runtime.read().state, captured = before.calculation.pivots["pivot-1"];
  let publications = 0; runtime.subscribe(() => publications++);
  expect(await runtime.execute(resize)).toMatchObject({status: "committed"});
  expect(publications).toBe(1);
  const after = runtime.read().state.calculation.pivots["pivot-1"];
  expect(after.sourceSnapshot.fields.map(field => field.id)).toEqual(["column_1", "column_2", "column-1"]);
  expect(after.sourceRevision).toBe(captured.sourceRevision + 1);
  expect(after.sourceSnapshot.records[0]["column-1"]).toEqual({kind: "number", value: 2});
  expect(captured.sourceSnapshot.fields).toHaveLength(2);
});
