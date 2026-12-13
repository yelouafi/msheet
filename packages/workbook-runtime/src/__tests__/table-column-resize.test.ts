import { expect, it } from "vitest";
import type {AuthoredTable as SpreadsheetTable} from "../model/workbook";
import { ownData } from "../internal/owned-data";
import { prepareTableColumnResize } from "../features/table-column-resize";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const grid = {rows: 100, cols: 100};
const table = ownData<SpreadsheetTable>({id: "t", sheetId: "s", name: "Sales", hasHeaders: true, showTotals: true,
  range: {start: {row: 3, col: 5}, end: {row: 8, col: 7}},
  columns: [{id: "a", name: "Amount", index: 0}, {id: "b", name: "Product", index: 1,
    calculatedFormula: "=[@Amount]*2", calculatedFormulaOverrides: {5: true}, total: {function: "sum"}},
  {id: "c", name: "Tax", index: 2}],
  filter: {hiddenRows: {}, criteria: {5: {type: "greaterThan", value: 1}, 7: {type: "greaterThan", value: 10}}, sort: {kind: "value", col: 7, order: "asc"}}});

it("retains stable definitions and normalizes only newly admitted column names", () => {
  const additions = [{id: "fresh-1", name: " amount "}, {id: "fresh-2", name: ""}];
  const result = prepareTableColumnResize(table, 5, additions, grid, budget());
  expect(result.table.range).toEqual({start: {row: 3, col: 5}, end: {row: 8, col: 9}});
  expect(result.addedColumns).toEqual([{id: "fresh-1", index: 3, name: "amount2"}, {id: "fresh-2", index: 4, name: "Column5"}]);
  expect(result.removedColumns).toEqual([]);
  table.columns.forEach((column, index) => expect(result.table.columns[index]).toBe(column));
  expect(result.table.filter).toBe(table.filter);
  additions[0].name = "changed";
  expect(result.table.columns[3].name).toBe("amount2");
  expect(Object.isFrozen(result.table.columns[3])).toBe(true);
});

it("releases full removed definitions and drops only filters owned by removed columns", () => {
  const result = prepareTableColumnResize(table, 2, [], grid, budget());
  expect(result.table.columns[1]).toBe(table.columns[1]);
  expect(result.removedColumns).toEqual([table.columns[2]]);
  expect(result.table.filter).toEqual({hiddenRows: {}, criteria: {5: {type: "greaterThan", value: 1}}});
  expect(result.table.range.end).toEqual({row: 8, col: 6});
  expect(table.filter?.sort?.col).toBe(7);
  const allButFirst = prepareTableColumnResize(table, 1, [], grid, budget());
  expect(allButFirst.removedColumns[0]).toBe(table.columns[1]);
  expect(allButFirst.removedColumns[0]).toMatchObject({calculatedFormulaOverrides: {5: true}, total: {function: "sum"}});
});

it("reuses no-op metadata and requires fresh caller-reserved identities on regrowth", () => {
  expect(prepareTableColumnResize(table, 3, [], grid, budget()).table).toBe(table);
  const shrunk = prepareTableColumnResize(table, 2, [], grid, budget()).table;
  const regrown = prepareTableColumnResize(shrunk, 3, [{id: "reserved-next", name: "Tax"}], grid, budget()).table;
  expect(regrown.columns[2].id).toBe("reserved-next");
  expect(regrown.columns[2]).not.toEqual(table.columns[2]);
  expect(regrown.filter?.sort).toBeUndefined();
  expect(() => prepareTableColumnResize(shrunk, 3, [{id: "a"}], grid, budget())).toThrow("distinct");
});

it("drops an empty filter after resizing but retains a surviving sort without criteria", () => {
  const criterion = {type: "greaterThan" as const, value: 10};
  const filtered = {...table, filter: {hiddenRows: {}, criteria: {7: criterion}, sort: {kind: "value" as const, col: 7, order: "asc" as const}}};
  expect(prepareTableColumnResize(filtered, 2, [], grid, budget()).table.filter).toBeUndefined();
  const sorted = {...filtered, filter: {...filtered.filter, sort: {...filtered.filter.sort, col: 5}}};
  expect(prepareTableColumnResize(sorted, 2, [], grid, budget()).table.filter).toEqual({
    hiddenRows: {}, criteria: {}, sort: {kind: "value", col: 5, order: "asc"},
  });
  expect(filtered.filter.criteria).toEqual({7: criterion});
});

it("rejects invalid geometry, malformed ownership and resource exhaustion without touching input", () => {
  for (const width of [0, -1, 1.5, NaN, Number.MAX_SAFE_INTEGER])
    expect(() => prepareTableColumnResize(table, width, [], grid, budget())).toThrow();
  expect(() => prepareTableColumnResize(table, 4, [], grid, budget())).toThrow("geometry");
  expect(() => prepareTableColumnResize({...table, columns: [...table.columns].reverse()}, 3, [], grid, budget())).toThrow("ownership");
  expect(() => prepareTableColumnResize(table, 5, [{id: "new"}, {id: "new"}], grid, budget())).toThrow("distinct");
  expect(() => prepareTableColumnResize(table, 2, [], grid, createCalculationBudget(resolveCalculationLimits({maxCellReads: 3})))).toThrow("limit");
  expect(table.columns).toHaveLength(3);
  expect(table.filter?.criteria[7]).toEqual({type: "greaterThan", value: 10});
});
