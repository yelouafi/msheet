import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { readStoredCell } from "../internal/cell-store";
import type { CalculatedCell } from "../model/workbook";

const sheetId = "sheet-1", tableId = "table-1";
const visible = {kind: "table.setTotalsVisible" as const, tableId, visible: true};
const sum = {kind: "table.setColumnTotal" as const, tableId, columnId: "column_2", total: {kind: "aggregate" as const, function: "sum" as const}};
const value = (runtime: WorkbookRuntime, row: number, col: number) => readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells[sheetId], row, col);
async function fixture() {
  const runtime = new WorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Name"}, {row: 0, col: 1, input: "Amount"},
    {row: 1, col: 1, input: "9"}, {row: 2, col: 1, input: "3"},
    {row: 0, col: 4, input: "=Sales[[#Totals],[Amount]]*2"},
  ]});
  await runtime.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  return runtime;
}

it("publishes totals geometry, configured content and recovered references once with exact history", async () => {
  const runtime = await fixture(); await runtime.execute(sum);
  await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 3, col: 1, format: {bgColor: "#ff0000"}}]});
  const before = runtime.read().state;
  const observed: unknown[] = []; const unsubscribe = runtime.subscribe(() => observed.push(value(runtime, 0, 4)));
  const result = await runtime.execute(visible);
  expect(result.status).toBe("committed"); if (result.status !== "committed") return;
  const after = runtime.read().state;
  expect(after.document.tables[tableId]).toMatchObject({showTotals: true, range: {end: {row: 3, col: 1}}});
  expect(observed).toMatchObject([{value: {value: {value: 24}}}]);
  expect(value(runtime, 3, 1)).toMatchObject({value: {value: {value: 12}}});
  expect(readStoredCell(after.document.sheets[sheetId].cells, 3, 1)).toMatchObject({value: {format: {bgColor: "#ff0000"}}});
  unsubscribe();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
  expect(await runtime.execute(visible)).toMatchObject({status: "unchanged"});
  expect(await runtime.execute({...visible, visible: false})).toMatchObject({status: "committed"});
  expect(runtime.read().state.document.tables[tableId]).toMatchObject({range: {end: {row: 2, col: 1}}});
  expect(readStoredCell(runtime.read().state.document.sheets[sheetId].cells, 3, 1)).toMatchObject({value: {content: {input: "", value: null}, format: {bgColor: "#ff0000"}}});
  expect(readStoredCell(runtime.read().state.document.sheets[sheetId].cells, 3, 0)).toEqual({present: false});
  expect(value(runtime, 0, 4)).toMatchObject({value: {value: {kind: "error", type: "#REF!"}}});
});

it("settles filters, preserves the data body through sorting and materializes custom totals", async () => {
  const runtime = await fixture();
  expect(await runtime.execute({kind: "workbook.batch", commands: [sum, visible,
    {kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria: {1: {type: "greaterThan", value: 5}}},
  ]})).toMatchObject({status: "committed"});
  expect(value(runtime, 3, 1)).toMatchObject({value: {value: {value: 9}}});
  expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({2: true});
  expect(await runtime.execute({kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria: {1: {type: "greaterThan", value: 0}}})).toMatchObject({status: "committed"});
  expect(runtime.snapshot().cell(sheetId, {row: 3, col: 1})?.value).toEqual({kind: "number", value: 12});
  expect(await runtime.execute({kind: "table.sort", tableId, keys: [{kind: "value", col: 1, order: "asc"}]})).toMatchObject({status: "committed"});
  expect([1, 2].map(row => runtime.snapshot().cell(sheetId, {row, col: 1})?.value)).toEqual([{kind: "number", value: 3}, {kind: "number", value: 9}]);
  expect(runtime.snapshot().cell(sheetId, {row: 3, col: 1})?.value).toEqual({kind: "number", value: 12});
  expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({});
  await runtime.execute({...sum, total: {kind: "formula", formula: "=SUM(Sales[Amount])*3"}});
  expect(value(runtime, 3, 1)).toMatchObject({value: {value: {value: 36}}});
  await runtime.execute({...sum, total: {kind: "none"}});
  expect(value(runtime, 3, 1)).toEqual({present: false});
});

it("rejects occupied rows, neighboring tables and grid limits without consuming prepared metadata", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 0, input: "keep"}]});
  const before = runtime.read().state;
  let publications = 0; runtime.subscribe(() => publications++);
  expect(await runtime.execute({kind: "workbook.batch", commands: [sum, visible]})).toMatchObject({status: "rejected"});
  expect(runtime.read().state).toBe(before); expect(publications).toBe(0);
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 0, input: ""}]});
  await runtime.execute({kind: "table.create", sheetId, start: {row: 3, col: 0}, end: {row: 4, col: 0}, hasHeaders: false});
  expect(await runtime.execute(visible)).toMatchObject({status: "rejected"});
  const small = new WorkbookRuntime({rows: 2, cols: 2}, () => {});
  await small.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 0}});
  const smallBefore = small.read().state;
  expect(await small.execute(visible)).toMatchObject({status: "rejected"});
  expect(small.read().state).toBe(smallBefore);
});

it("changes only the targeted total and can reassert a definition after a manual cell edit", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "workbook.batch", commands: [sum, visible]});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 0, input: "Custom caption"}, {row: 3, col: 1, input: "99"}]});
  const before = runtime.read().state;
  const caption = readStoredCell(before.document.sheets[sheetId].cells, 3, 0);
  const result = await runtime.execute(sum);
  expect(result.status).toBe("committed"); if (result.status !== "committed") return;
  expect(value(runtime, 3, 1)).toMatchObject({value: {value: {value: 12}}});
  const retained = readStoredCell(runtime.read().state.document.sheets[sheetId].cells, 3, 0);
  expect(retained.present && caption.present && retained.value === caption.value).toBe(true);
  expect(await runtime.execute(sum)).toMatchObject({status: "unchanged"});
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  expect(await runtime.execute({...sum, total: {kind: "aggregate", function: "average"}})).toMatchObject({status: "committed"});
  expect(value(runtime, 3, 1)).toMatchObject({value: {value: {value: 6}}});
  expect(readStoredCell(runtime.read().state.document.sheets[sheetId].cells, 3, 0)).toMatchObject({value: {content: {input: "Custom caption"}}});
});
