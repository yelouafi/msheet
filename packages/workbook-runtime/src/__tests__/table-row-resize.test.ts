import { expect, it } from "vitest";
import type {AuthoredTable as SpreadsheetTable} from "../model/workbook";
import { prepareTableRowResize } from "../features/table-row-resize";
import { ownData } from "../internal/owned-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const grid = {rows: 100, cols: 20};
const table = ownData<SpreadsheetTable>({id: "t", name: "T", sheetId: "s", hasHeaders: true, showTotals: true,
  range: {start: {row: 5, col: 2}, end: {row: 10, col: 3}}, columns: [
    {id: "a", index: 0, name: "A", calculatedFormula: "=D7*2", calculatedFormulaOverrides: {6: true, 8: true, 9: true}, total: {function: "sum"}},
    {id: "b", index: 1, name: "B"},
  ], filter: {hiddenRows: {}, criteria: {2: {type: "greaterThan", value: 5}}}});

it("plans shrink geometry and clips only overrides outside the retained body", () => {
  const result = prepareTableRowResize(table, 2, grid, budget());
  expect(result.table.range).toEqual({start: {row: 5, col: 2}, end: {row: 8, col: 3}});
  expect(result.previousBody).toEqual({topLeft: {row: 6, col: 2}, bottomRight: {row: 9, col: 3}});
  expect(result.nextBody).toEqual({topLeft: {row: 6, col: 2}, bottomRight: {row: 7, col: 3}});
  expect([result.previousTotalRow, result.nextTotalRow]).toEqual([10, 8]);
  expect(result.table.columns[0].calculatedFormulaOverrides).toEqual({6: true});
  expect(result.table.columns[0].calculatedFormula).toBe("=D7*2");
  expect(result.table.columns[0].total).toBe(table.columns[0].total);
  expect(result.table.columns[1]).toBe(table.columns[1]);
  expect(result.table.filter).toBe(table.filter);
  expect(table.columns[0].calculatedFormulaOverrides).toEqual({6: true, 8: true, 9: true});
});

it("plans growth without inventing overrides for newly admitted rows", () => {
  const result = prepareTableRowResize(table, 8, grid, budget());
  expect(result.table.range.end.row).toBe(14);
  expect(result.nextTotalRow).toBe(14);
  expect(result.nextBody?.bottomRight.row).toBe(13);
  expect(result.table.columns[0]).toBe(table.columns[0]);
  expect(prepareTableRowResize(table, 4, grid, budget()).table).toBe(table);
  expect(Object.isFrozen(result.nextBody)).toBe(true);
});

it("distinguishes zero data rows from an unrepresentable zero-height table", () => {
  const result = prepareTableRowResize(table, 0, grid, budget());
  expect(result.nextBody).toBeNull(); expect(result.nextTotalRow).toBe(6);
  expect(result.table.columns[0].calculatedFormulaOverrides).toBeUndefined();
  expect(result.table.columns[0].calculatedFormula).toBe("=D7*2");
  const headerOnly = prepareTableRowResize({...table, showTotals: false}, 0, grid, budget());
  expect(headerOnly.table.range.end.row).toBe(5); expect(headerOnly.nextTotalRow).toBeNull();
  const totalsOnly = prepareTableRowResize({...table, hasHeaders: false}, 0, grid, budget());
  expect(totalsOnly.nextBody).toBeNull(); expect(totalsOnly.nextTotalRow).toBe(5);
  expect(() => prepareTableRowResize({...table, hasHeaders: false, showTotals: false}, 0, grid, budget())).toThrow("nonempty");
});

it("rejects malformed counts, coordinates and late resource failure without changing the table", () => {
  for (const rows of [-1, 1.5, Infinity, Number.MAX_SAFE_INTEGER, 99])
    expect(() => prepareTableRowResize(table, rows, grid, budget())).toThrow();
  expect(() => prepareTableRowResize(table, 4, {rows: 100, cols: 3}, budget())).toThrow("inside");
  expect(() => prepareTableRowResize(table, 8, grid, createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("limit");
  expect(table.range.end.row).toBe(10);
  expect(table.columns[0].calculatedFormulaOverrides).toEqual({6: true, 8: true, 9: true});
});
