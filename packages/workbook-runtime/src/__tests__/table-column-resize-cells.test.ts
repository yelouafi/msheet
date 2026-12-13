import { expect, it } from "vitest";
import type {AuthoredTable as SpreadsheetTable} from "../model/workbook";
import { ownData } from "../internal/owned-data";
import { CellEditor, readStoredCell } from "../internal/cell-store";
import type { AuthoredCell } from "../model/workbook";
import { prepareTableColumnResize } from "../features/table-column-resize";
import { prepareTableColumnResizeCells } from "../features/table-column-resize-cells";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const grid = {rows: 100, cols: 100};
const table = ownData<SpreadsheetTable>({id: "t", sheetId: "s", name: "Sales", hasHeaders: true, showTotals: true,
  range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}},
  columns: [{id: "a", name: "Amount", index: 0}, {id: "b", name: "Product", index: 1, total: {function: "sum"}}]});

it("canonicalizes only added headers and clears admitted totals while retaining body inputs and annotations", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(0, 2, {content: {kind: "formula", formula: "=1+2"}, format: {bold: true}, note: {author: "Author", text: "header note"}});
  editor.set(1, 2, {content: {kind: "formula", formula: "=A2*3"}});
  editor.set(3, 1, {content: {kind: "formula", formula: "=SUM(Sales[Product])"}});
  editor.set(3, 2, {content: {kind: "literal", input: "42", value: {kind: "number", value: 42}}, note: {author: "Author", text: "total note"}});
  const cells = editor.finish().cells;
  const next = prepareTableColumnResize(table, 3, [{id: "fresh", name: "Amount"}], grid, budget()).table;
  const result = prepareTableColumnResizeCells(table, next, cells, budget());
  expect(readStoredCell(result.cells, 0, 2)).toMatchObject({value: {content: {kind: "literal", input: "Amount2"}, format: {bold: true}, note: {author: "Author", text: "header note"}}});
  expect(readStoredCell(result.cells, 3, 2)).toMatchObject({value: {content: {kind: "literal", input: "", value: null}, note: {author: "Author", text: "total note"}}});
  for (const row of [1, 3]) expect(readStoredCell(result.cells, row, row === 1 ? 2 : 1)).toEqual(readStoredCell(cells, row, row === 1 ? 2 : 1));
  expect(readStoredCell(cells, 0, 2)).toMatchObject({value: {content: {kind: "formula"}}});
});

it("releases only departing total content, retaining headers and body cells", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  for (const row of [0, 1, 3]) editor.set(row, 1, {content: {kind: "formula", formula: "=1"}});
  const cells = editor.finish().cells;
  const next = prepareTableColumnResize(table, 1, [], grid, budget()).table;
  const result = prepareTableColumnResizeCells(table, next, cells, budget());
  expect(result.changes).toHaveLength(1);
  expect(readStoredCell(result.cells, 3, 1)).toEqual({present: false});
  for (const row of [0, 1]) expect(readStoredCell(result.cells, row, 1)).toEqual(readStoredCell(cells, row, 1));
  expect(prepareTableColumnResizeCells(table, table, cells, budget()).cells).toBe(cells);
});

it("keeps headerless inputs and rejects late resource exhaustion without changing the source", () => {
  const source = ownData({...table, hasHeaders: false});
  const next = prepareTableColumnResize(source, 4, [{id: "c"}, {id: "d"}], grid, budget()).table;
  const editor = new CellEditor<AuthoredCell>(null);
  for (const col of [2, 3]) for (const row of [0, 3]) editor.set(row, col, {content: {kind: "formula", formula: "=1"}});
  const cells = editor.finish().cells;
  const result = prepareTableColumnResizeCells(source, next, cells, budget());
  expect(readStoredCell(result.cells, 0, 2)).toEqual(readStoredCell(cells, 0, 2));
  expect(() => prepareTableColumnResizeCells(source, next, cells, createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("limit");
  expect(readStoredCell(cells, 3, 2)).toMatchObject({present: true});
  expect(() => prepareTableColumnResizeCells(source, {...next, sheetId: "other"}, cells, budget())).toThrow("retain");
});
