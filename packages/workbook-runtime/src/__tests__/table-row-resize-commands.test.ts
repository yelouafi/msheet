import {readSheetFilteredRows} from "../read-sheet-filtered-rows";
import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { readStoredCell } from "../internal/cell-store";
import type { CalculatedCell } from "../model/workbook";

const sheetId = "sheet-1", tableId = "table-1";
const resize = {kind: "table.resizeRows" as const, tableId, bodyRows: 4, newRowsPolicy: "preserve" as const, totalsContentPolicy: "reject" as const};
const value = (runtime: WorkbookRuntime, row: number, col: number) => readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells[sheetId], row, col);
async function fixture(totals = true) {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 0, col: 1, input: "Double"},
    {row: 1, col: 0, input: "9"}, {row: 2, col: 0, input: "3"},
    {row: 0, col: 4, input: totals ? "=Sales[[#Totals],[Double]]" : "=SUM(Sales[Double])"},
  ]});
  await runtime.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  await runtime.execute({kind: "table.setColumnFormula", tableId, columnId: "column_2", formula: "=[@Amount]*2", overridePolicy: "replace"});
  if (totals) await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "table.setColumnTotal", tableId, columnId: "column_2", total: {kind: "aggregate", function: "sum"}},
    {kind: "table.setTotalsVisible", tableId, visible: true},
  ]});
  return runtime;
}

it("grows body and totals with preserved new-row exceptions in one reversible publication", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 4, col: 0, input: "7"}, {row: 4, col: 1, input: "100"}]});
  await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 3, col: 1, format: {bold: true}}]});
  const before = runtime.read().state;
  const observed: unknown[] = []; const unsubscribe = runtime.subscribe(() => observed.push(value(runtime, 0, 4)));
  const result = await runtime.execute(resize);
  expect(result.status).toBe("committed"); if (result.status !== "committed") return;
  const after = runtime.read().state;
  expect(after.document.tables[tableId]).toMatchObject({range: {end: {row: 5, col: 1}}, columns: [{}, {calculatedFormulaOverrides: {4: true}}]});
  expect(observed).toMatchObject([{value: {value: {value: 124}}}]);
  expect(value(runtime, 3, 1)).toMatchObject({value: {value: {value: 0}}});
  expect(readStoredCell(after.document.sheets[sheetId].cells, 3, 1)).toMatchObject({value: {content: {formula: "=[@Amount]*2"}, format: {bold: true}}});
  expect(value(runtime, 4, 1)).toMatchObject({value: {value: {value: 100}}});
  unsubscribe();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
  expect(await runtime.execute(resize)).toMatchObject({status: "unchanged"});
});

it("shrinks without totals while preserving released row formulas and dropping obsolete filter exclusions", async () => {
  const runtime = await fixture(false);
  await runtime.execute({kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria: {0: {type: "greaterThan", value: 5}}});
  const result = await runtime.execute({...resize, bodyRows: 1});
  expect(result.status).toBe("committed");
  expect(readStoredCell(runtime.read().state.document.sheets[sheetId].cells, 2, 1)).toMatchObject({value: {content: {formula: "=$A3*2"}}});
  expect(value(runtime, 2, 1)).toMatchObject({value: {value: {value: 6}}});
  expect(value(runtime, 0, 4)).toMatchObject({value: {value: {value: 18}}});
  expect(readSheetFilteredRows(runtime.read().state.document, sheetId)).toEqual({});
});

it("requires an explicit totals overwrite policy on shrink and rolls back earlier batch work on collision", async () => {
  const runtime = await fixture(), before = runtime.read().state;
  let publications = 0; runtime.subscribe(() => publications++);
  expect(await runtime.execute({...resize, bodyRows: 1})).toMatchObject({status: "rejected"});
  expect(runtime.read().state).toBe(before); expect(publications).toBe(0);
  expect(await runtime.execute({...resize, bodyRows: 1, totalsContentPolicy: "replace"})).toMatchObject({status: "committed"});
  expect(value(runtime, 2, 1)).toMatchObject({value: {value: {value: 18}}});
  expect(readStoredCell(runtime.read().state.document.sheets[sheetId].cells, 3, 1)).toEqual({present: false});
  const shrunk = runtime.read().state;
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId, writes: [{row: 5, col: 0, input: "conflict"}]}, resize,
  ]})).toMatchObject({status: "rejected"});
  expect(runtime.read().state).toBe(shrunk);
});

it("refreshes table-backed Pivot sources against the complete resized body", async () => {
  const runtime = await fixture(false);
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "pivot.create", name: "Report", sheetId: "sheet-2", anchor: {row: 0, col: 0},
    source: {kind: "table", tableId, refreshPolicy: "onSourceChange"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "column_2", caption: "Sum", summarizeBy: "sum"}]}});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 0, input: "10"}, {row: 3, col: 1, input: "999"}]});
  let publications = 0; runtime.subscribe(() => publications++);
  expect(await runtime.execute({...resize, bodyRows: 3, newRowsPolicy: "replace"})).toMatchObject({status: "committed"});
  expect(publications).toBe(1);
  expect(value(runtime, 3, 1)).toMatchObject({value: {value: {value: 20}}});
  expect(runtime.read().state.calculation.pivots["pivot-1"]).toMatchObject({sourceRevision: 2, resultRevision: 2,
    sourceSnapshot: {records: [{column_2: {value: 18}}, {column_2: {value: 6}}, {column_2: {value: 20}}]}});
});
