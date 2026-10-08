import { expect, it } from "vitest";
import { validateRowSortRegion } from "../features/row-sort-guards";
import { createEmptyWorkbook } from "../model/create-workbook";
import { CellEditor } from "../internal/cell-store";
import type { CalculatedCell } from "../model/workbook";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const bounds = {topLeft: {row: 1, col: 1}, bottomRight: {row: 3, col: 2}};
const sheet = createEmptyWorkbook().document.sheets["sheet-1"];
const input = {sheet, calculated: null, tables: []};

it("rejects intersecting merges and complete generated footprints, including blank Pivot cells", () => {
  const range = {start: {row: 0, col: 0}, end: {row: 1, col: 1}};
  expect(() => validateRowSortRegion({...input, sheet: {...sheet, merges: {"0:0": range}}}, bounds, budget())).toThrow("merged");
  expect(() => validateRowSortRegion({...input, generated: {cells: null,
    regions: [{sheetId: sheet.id, anchor: range.start, range, width: 2, height: 2}]}}, bounds, budget())).toThrow("Pivot");
  expect(() => validateRowSortRegion({...input, sheet: {...sheet, merges: {"0:0": {start: {row: 0, col: 0}, end: {row: 0, col: 1}}}}}, bounds, budget())).not.toThrow();
});

it("rejects a spill child even when its anchor is outside the sorted body", () => {
  const editor = new CellEditor<CalculatedCell>(null);
  editor.set(1, 1, {value: null, spill: {kind: "child", anchor: {row: 0, col: 0}}});
  const calculated = editor.finish().cells;
  expect(() => validateRowSortRegion({...input, calculated}, bounds, budget())).toThrow("spilled array");
  expect(() => validateRowSortRegion({...input, calculated}, {topLeft: {row: 2, col: 1}, bottomRight: {row: 3, col: 2}}, budget())).not.toThrow();
});

it("validates body coordinates and spends budget on sparse candidates rather than empty area", () => {
  expect(() => validateRowSortRegion(input, {topLeft: {row: -1, col: 1}, bottomRight: bounds.bottomRight}, budget())).toThrow("inside");
  expect(() => validateRowSortRegion(input, {topLeft: {row: 4, col: 1}, bottomRight: bounds.bottomRight}, budget())).toThrow("inside");
  expect(() => validateRowSortRegion(input, {topLeft: {row: 1, col: 1}, bottomRight: {row: sheet.gridRows, col: 2}}, budget())).toThrow("inside");
  const editor = new CellEditor<CalculatedCell>(null);
  editor.set(1, 1, {value: {kind: "number", value: 10}});
  editor.set(2, 1, {value: null});
  const sparse = {...input, sheet: {...sheet, gridCols: 100_000_001}, calculated: editor.finish().cells};
  const wide = {...bounds, bottomRight: {row: 3, col: 100_000_000}};
  expect(() => validateRowSortRegion(sparse, wide, createCalculationBudget(resolveCalculationLimits({maxCellReads: 2})))).not.toThrow();
  expect(() => validateRowSortRegion(sparse, wide, createCalculationBudget(resolveCalculationLimits({maxCellReads: 1})))).toThrow("limit");
});
