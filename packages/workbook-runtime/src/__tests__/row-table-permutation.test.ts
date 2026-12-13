import { expect, it } from "vitest";
import type {AuthoredTable as SpreadsheetTable} from "../model/workbook";
import { prepareRowTablePermutation } from "../features/row-table-permutation";
import { ownData } from "../internal/owned-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const bounds = {topLeft: {row: 2, col: 1}, bottomRight: {row: 4, col: 2}};
const table: SpreadsheetTable = {id: "table", name: "Sales", sheetId: "s", hasHeaders: true, showTotals: true,
  range: {start: {row: 0, col: 1}, end: {row: 6, col: 2}}, columns: [
    {id: "a", name: "Amount", index: 0, calculatedFormula: "=B2*2", calculatedFormulaOverrides: {1: true, 2: true, 5: true}},
    {id: "b", name: "Other", index: 1, calculatedFormulaOverrides: {3: true}},
  ]};

it("moves absolute override rows with complete records and preserves all outside owners", () => {
  const current = ownData({table, other: {...table, id: "other", sheetId: "other"}});
  const moved = prepareRowTablePermutation(current, "s", bounds, [3, 4, 2], budget());
  expect(moved.table.columns[0].calculatedFormulaOverrides).toEqual({1: true, 4: true, 5: true});
  expect(moved.table.columns[1].calculatedFormulaOverrides).toEqual({2: true});
  expect(moved.table.columns[0].calculatedFormula).toBe("=B2*2");
  expect(moved.table.range).toBe(current.table.range);
  expect(moved.other).toBe(current.other);
  expect(prepareRowTablePermutation(moved, "s", bounds, [4, 2, 3], budget())).toEqual(current);
  expect(current.table.columns[0].calculatedFormulaOverrides).toEqual({1: true, 2: true, 5: true});
  expect(Object.isFrozen(moved.table.columns[0].calculatedFormulaOverrides)).toBe(true);
});

it("rejects partial records, headers, totals and exchange with outside rows", () => {
  const current = ownData({table});
  for (const [top, bottom, left, right] of [[2, 4, 2, 2], [0, 2, 1, 2], [4, 6, 1, 2], [2, 7, 1, 2]]) {
    const invalid = {topLeft: {row: top, col: left}, bottomRight: {row: bottom, col: right}};
    expect(() => prepareRowTablePermutation(current, "s", invalid, Array.from({length: bottom - top + 1}, (_, i) => top + i), budget())).toThrow("complete records");
  }
  // Headerless tables include their first row in the data body.
  const headerless = ownData({table: {...table, hasHeaders: false}});
  expect(() => prepareRowTablePermutation(headerless, "s", {topLeft: {row: 0, col: 1}, bottomRight: {row: 2, col: 2}}, [2, 1, 0], budget())).not.toThrow();
});

it("preserves identity for no-op maps and rejects malformed flags or exhausted budgets", () => {
  const current = ownData({table});
  expect(prepareRowTablePermutation(current, "s", bounds, [2, 3, 4], budget())).toBe(current);
  expect(prepareRowTablePermutation(current, "unrelated", bounds, [4, 3, 2], budget())).toBe(current);
  expect(() => prepareRowTablePermutation(current, "s", bounds, [2, 2, 4], budget())).toThrow("bijection");
  const invalid = ownData({table: {...table, columns: [{...table.columns[0], calculatedFormulaOverrides: {"02": true as const}}]}});
  expect(() => prepareRowTablePermutation(invalid, "s", bounds, [4, 3, 2], budget())).toThrow("override");
  expect(() => prepareRowTablePermutation(current, "s", bounds, [4, 3, 2], createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 4})))).toThrow("limit");
  expect(current.table.columns[0].calculatedFormulaOverrides).toEqual({1: true, 2: true, 5: true});
});
