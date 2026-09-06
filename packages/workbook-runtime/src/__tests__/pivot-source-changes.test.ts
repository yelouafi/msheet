import { expect, it } from "vitest";
import { CellEditor } from "../internal/cell-store";
import { pivotSourceInputsChanged, type PivotSourceInputs } from "../features/pivot-source-changes";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { AuthoredCell } from "../model/workbook";

const literal = (value: number): AuthoredCell => ({content: {kind: "literal", input: String(value), value: {kind: "number", value}}});

it("bounds source comparison reads independently of unrelated rows and columns", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(0, 0, literal(1)); editor.set(1, 0, literal(2));
  for (let row = 0; row < 4096; row++) editor.set(row, 2, literal(row));
  const cells = editor.finish().cells;
  const outside = new CellEditor(cells); outside.set(1, 2, literal(-1));
  const before: PivotSourceInputs = {
    source: {id: "source", kind: "range", sheetId: "sheet", revision: 1,
      range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["value"], refreshPolicy: "manual"},
    sheet: {cells, gridRows: 4096, gridCols: 3}, calculated: null,
  };
  const after = {...before, sheet: {...before.sheet!, cells: outside.finish().cells}};
  const budget = createCalculationBudget(resolveCalculationLimits({maxCellReads: 4}));
  expect(pivotSourceInputsChanged(before, after, budget)).toBe(false);
  expect(budget.remaining("maxCellReads")).toBe(0);
  const inside = new CellEditor(after.sheet.cells); inside.set(1, 0, literal(-2));
  expect(pivotSourceInputsChanged(before, {...after, sheet: {...after.sheet, cells: inside.finish().cells}},
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 4})))).toBe(true);
});
