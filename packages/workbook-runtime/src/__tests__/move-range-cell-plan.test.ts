import {expect, it} from "vitest";
import {createFormulaFunctionRegistry} from "@msheet/formula-language";
import {moveRangeCells, planMoveRangeCells} from "../features/move-range-cells";
import {CellEditor, storedCells} from "../internal/cell-store";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import type {AuthoredCell} from "../model/workbook";

it("pauses overlapping relocation without exposing draft cells and matches synchronous completion", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  for (let row = 0; row < 400; row++) editor.set(row, 0,
    {content: {kind: "literal", input: String(row), value: String(row)}});
  const cells = editor.finish().cells;
  const original = [...storedCells(cells)];
  const args = () => [[{id: "a", name: "Sheet1", rows: 600, cols: 3, cells}], "a", "a",
    {topLeft: {row: 0, col: 0}, bottomRight: {row: 399, col: 0}}, {row: 1, col: 0},
    createCalculationBudget(resolveCalculationLimits()),
    {sourceSheetId: "a", targetSheetId: "a", sourceSheetName: "Sheet1", targetSheetName: "Sheet1",
      sourceLocalNames: [], unresolvedSourceNames: [], shadowedWorkbookNames: [], workbookQualifier: null},
    createFormulaFunctionRegistry([], {includeDefaultPacks: false})] as const;
  const plan = planMoveRangeCells(...args());
  let step = plan.next(), pauses = 0;
  while (!step.done) {
    pauses++;
    expect(step.value).toBeUndefined();
    expect([...storedCells(cells)]).toEqual(original);
    step = plan.next();
  }
  expect(pauses).toBeGreaterThan(5);
  expect(step.value).toEqual(moveRangeCells(...args()));
  expect([...storedCells(step.value[0].cells)].sort((a, b) => a[0] - b[0]))
    .toEqual([...original].sort((a, b) => a[0] - b[0]).map(([row, col, cell]) => [row + 1, col, cell]));
});
