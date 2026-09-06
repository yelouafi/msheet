import { expect, it } from "vitest";
import type { AuthoredTable } from "../model/workbook";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import { prepareStructuralTable } from "../features/structural-table";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const table = ownData<AuthoredTable>({id: "t", sheetId: "s", name: "Sales", hasHeaders: true, showTotals: true,
  range: {start: {row: 3, col: 5}, end: {row: 8, col: 7}},
  columns: [{id: "a", name: "Amount", index: 0}, {id: "b", name: "Product", index: 1,
    calculatedFormula: "=[@Amount]*2", calculatedFormulaOverrides: {5: true, 6: true}, totalOverride: {kind: "literal", input: "9", value: {kind: "number", value: 9}}, total: {function: "sum"}},
  {id: "c", name: "Tax", index: 2}],
  filter: {criteria: {5: {type: "greaterThan", value: 1}, 7: {type: "greaterThan", value: 10}}, sort: {kind: "value", col: 7, order: "asc"}}});

it("inserts columns inside coverage without changing surviving identities or names", () => {
  const additions = [{id: "new", name: "Product"}];
  const result = prepareStructuralTable(table, "col", new AxisSplice("insert", 100, 6, 1), additions, budget());
  expect(result.table!.range.end.col).toBe(8);
  expect(result.table!.columns.map(column => [column.id, column.name, column.index])).toEqual([
    ["a", "Amount", 0], ["new", "Product2", 1], ["b", "Product", 2], ["c", "Tax", 3]]);
  expect(result.table!.columns[2]).toMatchObject({calculatedFormulaOverrides: {5: true, 6: true}, totalOverride: {kind: "literal", input: "9", value: {kind: "number", value: 9}}});
  expect(result.table!.filter).toEqual({criteria: {5: {type: "greaterThan", value: 1}, 8: {type: "greaterThan", value: 10}}, sort: {kind: "value", col: 8, order: "asc"}});
  additions[0].name = "changed";
  expect(result.addedColumns[0].name).toBe("Product2");
  expect(Object.isFrozen(result.table!.columns)).toBe(true);
});

it("deletes column owners and their filters without reusing retired identities", () => {
  const result = prepareStructuralTable(table, "col", new AxisSplice("delete", 100, 6, 2), [], budget());
  expect(result.table!.columns).toEqual([table.columns[0]]);
  expect(result.removedColumns).toEqual(table.columns.slice(1));
  expect(result.table!.filter).toEqual({criteria: {5: {type: "greaterThan", value: 1}}});
  const gone = prepareStructuralTable(table, "col", new AxisSplice("delete", 100, 4, 5), [], budget());
  expect(gone.table).toBeNull();
  expect(gone.removedColumns).toEqual(table.columns);
});

it("moves row overrides and removes deleted header/totals roles without promoting body rows", () => {
  const inserted = prepareStructuralTable(table, "row", new AxisSplice("insert", 100, 5, 2), [], budget()).table!;
  expect(inserted.columns[1].calculatedFormulaOverrides).toEqual({7: true, 8: true});
  expect(inserted.range).toEqual({start: {row: 3, col: 5}, end: {row: 10, col: 7}});
  const deleted = prepareStructuralTable(table, "row", new AxisSplice("delete", 100, 3, 3), [], budget()).table!;
  expect(deleted.hasHeaders).toBe(false);
  expect(deleted.showTotals).toBe(true);
  expect(deleted.columns[1].calculatedFormulaOverrides).toEqual({3: true});
  const totals = prepareStructuralTable(table, "row", new AxisSplice("delete", 100, 8, 1), [], budget()).table!;
  expect(totals.showTotals).toBe(false);
  expect(totals.columns[1].totalOverride).toEqual(table.columns[1].totalOverride);
});

it("distinguishes boundary moves from growth and rejects malformed reservations or exhausted budgets", () => {
  const moved = prepareStructuralTable(table, "col", new AxisSplice("insert", 100, 5, 2), [], budget());
  expect(moved.table!.range).toEqual({start: {row: 3, col: 7}, end: {row: 8, col: 9}});
  expect(moved.table!.columns).toEqual(table.columns);
  expect(prepareStructuralTable(table, "col", new AxisSplice("insert", 100, 8, 2), [], budget()).table).toBe(table);
  expect(() => prepareStructuralTable(table, "col", new AxisSplice("insert", 100, 6, 1), [], budget())).toThrow("exact");
  expect(() => prepareStructuralTable(table, "col", new AxisSplice("insert", 100, 6, 1), [{id: "b"}], budget())).toThrow("distinct");
  expect(() => prepareStructuralTable(table, "row", new AxisSplice("insert", 100, 5, 1), [],
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 1})))).toThrow("limit");
  expect(table.columns[1].calculatedFormulaOverrides).toEqual({5: true, 6: true});
});
