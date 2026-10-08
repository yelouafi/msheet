import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readStoredCell } from "../internal/cell-store";
import type { CalculatedCell } from "../model/workbook";

const sheetId = "sheet-1";
const command = {kind: "table.setColumnFormula" as const, tableId: "table-1", columnId: "column_2", formula: "=A2*2", overridePolicy: "replace" as const};
const values = (runtime: WorkbookRuntime) => [1, 2, 3].map(row => readStoredCell<CalculatedCell>(runtime.read().state.calculation.cells[sheetId], row, 1));
async function fixture() {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 0, col: 1, input: "Double"},
    {row: 1, col: 0, input: "9"}, {row: 2, col: 0, input: "3"}, {row: 3, col: 0, input: "6"},
    {row: 0, col: 4, input: "=B2+B3+B4"},
  ]});
  await runtime.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 3, col: 1}});
  return runtime;
}

it("publishes column definition, row formulas and dependents together with exact history and preserved formats", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 2, col: 1, format: {bgColor: "#ff0000"}}]});
  const before = runtime.read().state;
  const observations: unknown[] = []; const unsubscribe = runtime.subscribe(() => observations.push(values(runtime)));
  const result = await runtime.execute(command);
  expect(result.status).toBe("committed"); if (result.status !== "committed") return;
  const after = runtime.read().state;
  expect(observations).toMatchObject([[{value: {value: {value: 18}}}, {value: {value: {value: 6}}}, {value: {value: {value: 12}}}]]);
  expect(readStoredCell(after.calculation.cells[sheetId], 0, 4)).toMatchObject({value: {value: {value: 36}}});
  expect(readStoredCell(after.document.sheets[sheetId].cells, 2, 1)).toMatchObject({value: {content: {formula: "=A3*2"}, format: {bgColor: "#ff0000"}}});
  expect(after.document.tables["table-1"].columns[1].calculatedFormula).toBe("=A2*2");
  unsubscribe();
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
  expect(await runtime.execute(command)).toMatchObject({status: "unchanged"});
});

it("keeps ordinary cell edits local, tracks blank overrides, and explicitly preserves or replaces exceptions", async () => {
  const runtime = await fixture(); await runtime.execute(command);
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "=A3*10"}, {row: 3, col: 1, input: ""}]});
  let column = runtime.read().state.document.tables["table-1"].columns[1];
  expect(column.calculatedFormula).toBe("=A2*2");
  expect(column.calculatedFormulaOverrides).toEqual({2: true, 3: true});
  expect(values(runtime)[0]).toMatchObject({value: {value: {value: 18}}});
  await runtime.execute({...command, formula: "=A2*3", overridePolicy: "preserve"});
  expect(values(runtime)).toMatchObject([{value: {value: {value: 27}}}, {value: {value: {value: 30}}}, {present: false}]);
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "=A3*3"}]});
  expect(runtime.read().state.document.tables["table-1"].columns[1].calculatedFormulaOverrides).toEqual({3: true});
  await runtime.execute({...command, formula: "=A2*3"});
  column = runtime.read().state.document.tables["table-1"].columns[1];
  expect(column.calculatedFormulaOverrides).toBeUndefined();
  expect(values(runtime)).toMatchObject([{value: {value: {value: 27}}}, {value: {value: {value: 9}}}, {value: {value: {value: 18}}}]);
  const cells = runtime.read().state.document.sheets[sheetId].cells;
  await runtime.execute({...command, formula: null});
  expect(runtime.read().state.document.tables["table-1"].columns[1].calculatedFormula).toBeUndefined();
  expect(runtime.read().state.document.sheets[sheetId].cells).toBe(cells);
});

it("preserves overrides through sorting and rewrites structured column definitions with header changes", async () => {
  const runtime = await fixture();
  await runtime.execute({...command, formula: "=[@Amount]*2"});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "100"}]});
  await runtime.execute({kind: "table.sort", tableId: "table-1", keys: [{kind: "value", col: 0, order: "asc"}]});
  expect(runtime.read().state.document.tables["table-1"].columns[1].calculatedFormulaOverrides).toEqual({3: true});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Revenue"}]});
  expect(runtime.read().state.document.tables["table-1"].columns[1].calculatedFormula).toBe("=[@Revenue]*2");
  await runtime.execute({...command, formula: "=[@Revenue]*3", overridePolicy: "preserve"});
  expect(values(runtime)).toMatchObject([{value: {value: {value: 9}}}, {value: {value: {value: 18}}}, {value: {value: {value: 100}}}]);
});

it("rejects invalid definitions and later batch failures without partial column publication", async () => {
  const runtime = await fixture(), before = runtime.read().state;
  let publications = 0; runtime.subscribe(() => publications++);
  for (const change of [{columnId: "missing"}, {formula: "123"}, {formula: "= "}])
    expect(await runtime.execute({...command, ...change})).toMatchObject({status: "rejected"});
  expect(await runtime.execute({kind: "workbook.batch", commands: [command, {...command, tableId: "missing"}]})).toMatchObject({status: "rejected"});
  expect(publications).toBe(0); expect(runtime.read().state).toBe(before);
  expect(await runtime.execute(command)).toMatchObject({status: "committed"});
});
