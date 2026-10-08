import {expect, it} from "vitest";
import {copyRangeCells, planCopyRangeCells} from "../features/copy-range-cells";
import {CellEditor, readStoredCell, storedCells} from "../internal/cell-store";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import type {AuthoredCell} from "../model/workbook";

it("pauses overlapping copies without exposing drafts and retains relative formulas", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  for (let row = 0; row < 400; row++) editor.set(row, 0,
    {content: {kind: "formula", formula: `=B${row + 1}+$C$1`}, note: {author: "Ada", text: String(row)}});
  const cells = editor.finish().cells, retained = [...storedCells(cells)];
  const args = () => [{cells, name: "Sheet1", rows: 500, cols: 4}, {cells, rows: 500, cols: 4},
    {topLeft: {row: 0, col: 0}, bottomRight: {row: 399, col: 0}}, {row: 1, col: 0},
    createCalculationBudget(resolveCalculationLimits())] as const;
  const plan = planCopyRangeCells(...args());
  let step = plan.next(), pauses = 0;
  while (!step.done) {
    expect(step.value).toBeUndefined();
    expect([...storedCells(cells)]).toEqual(retained);
    pauses++;
    step = plan.next();
  }
  expect(pauses).toBeGreaterThan(5);
  expect(step.value).toEqual(copyRangeCells(...args()));
  expect(readStoredCell(step.value.cells, 0, 0)).toEqual(readStoredCell(cells, 0, 0));
  for (let row = 1; row <= 400; row++) expect(readStoredCell(step.value.cells, row, 0)).toEqual({present: true,
    value: {content: {kind: "formula", formula: `=B${row + 1}+$C$1`}, note: {author: "Ada", text: String(row - 1)}}});
  expect(Object.isFrozen(step.value.changes)).toBe(true);
});
