import { expect, it } from "vitest";
import type { SpreadsheetTable } from "@msheet/core/types";
import { ownData } from "../internal/owned-data";
import { prepareTablePivotSource } from "../features/table-pivot-source";
import { preparePivotSource } from "../features/pivot-source";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { AuthoredCell, PivotSource } from "../model/workbook";
import { CellEditor } from "../internal/cell-store";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const source = ownData<PivotSource>({id: "source", kind: "table", tableId: "t", revision: 8, refreshPolicy: "manual"});
const table = ownData<SpreadsheetTable>({id: "t", name: "Sales", sheetId: "s", hasHeaders: true, showTotals: true,
  range: {start: {row: 2, col: 3}, end: {row: 5, col: 4}},
  columns: [{id: "amount", name: "Amount", index: 1}, {id: "region", name: "Region", index: 0}]});
const grid = {rows: 20, cols: 10};

it.each([
  {hasHeaders: true, showTotals: true, end: 5, rows: [3, 4]},
  {hasHeaders: false, showTotals: true, end: 5, rows: [2, 3, 4]},
  {hasHeaders: true, showTotals: false, end: 5, rows: [3, 4, 5]},
  {hasHeaders: false, showTotals: false, end: 5, rows: [2, 3, 4, 5]},
  {hasHeaders: true, showTotals: true, end: 3, rows: []},
  {hasHeaders: false, showTotals: true, end: 2, rows: []},
])("preserves source captures across ownership removal: %j", ({hasHeaders, showTotals, end, rows}) => {
  const candidate = {...table, hasHeaders, showTotals, range: {...table.range, end: {row: end, col: 4}}};
  const migrated = prepareTablePivotSource(source, candidate, grid, budget());
  expect(migrated).toMatchObject({id: "source", kind: "region", revision: 8, refreshPolicy: "manual", sheetId: "s",
    headerRow: hasHeaders ? 2 : null, fields: [{id: "region", name: "Region", sourceColumn: 3}, {id: "amount", name: "Amount", sourceColumn: 4}]});
  if (!rows.length) expect(migrated).toMatchObject({dataRange: null});
  const editor = new CellEditor<AuthoredCell>(null);
  for (let row = 2; row <= 5; row++) for (let col = 3; col <= 4; col++)
    editor.set(row, col, {content: {kind: "literal", input: `${row}`, value: {kind: "number", value: row}}});
  const sheet = {id: "s", gridRows: grid.rows, gridCols: grid.cols, cells: editor.finish().cells};
  const before = preparePivotSource({source, table: candidate, sheet, calculatedCells: null, budget: budget()});
  const after = preparePivotSource({source: migrated, sheet, calculatedCells: null, budget: budget()});
  const {source: _old, ...oldCapture} = before, {source: _new, ...newCapture} = after;
  expect(newCapture).toEqual(oldCapture);
  expect(after.sourceRows).toEqual(rows);
  expect(Object.isFrozen(migrated)).toBe(true);
  expect(prepareTablePivotSource(migrated, candidate, grid, budget())).toBe(migrated);
});

it("leaves unrelated ownership intact and rejects invalid geometry or exhausted budgets without changing inputs", () => {
  const unrelated = ownData<PivotSource>({...source, kind: "table", tableId: "another"});
  expect(prepareTablePivotSource(unrelated, table, grid, budget())).toBe(unrelated);
  expect(() => prepareTablePivotSource(source, table, {rows: 3, cols: 10}, budget())).toThrow();
  expect(() => prepareTablePivotSource(source, table, grid, createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("limit");
  expect(source).toMatchObject({kind: "table", revision: 8, tableId: "t"});
  expect(table.columns.map(column => column.id)).toEqual(["amount", "region"]);
});
