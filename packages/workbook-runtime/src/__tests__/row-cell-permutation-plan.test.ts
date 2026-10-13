import {logicalStorageData} from "./helpers/logical-storage-data";
import {expect, it} from "vitest";
import {planRowCellPermutation, prepareRowCellPermutation} from "../features/row-cell-permutation";
import {CellEditor, readStoredCell, storedCells} from "../internal/cell-store";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import type {AuthoredCell} from "../model/workbook";

it("pauses row placement without exposing drafts and preserves formulas and metadata", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  for (let row = 0; row < 400; row++) editor.set(row, 1,
    {content: {kind: "formula", formula: `=A${row + 1}+$C$1`}, note: {author: "Ada", text: String(row)}});
  const cells = editor.finish().cells, retained = [...storedCells(cells)];
  const args = () => [cells, {topLeft: {row: 0, col: 1}, bottomRight: {row: 399, col: 1}},
    Array.from({length: 400}, (_, row) => 399 - row), createCalculationBudget(resolveCalculationLimits())] as const;
  const plan = planRowCellPermutation(...args());
  let step = plan.next(), pauses = 0;
  while (!step.done) {
    expect(step.value).toBeUndefined();
    expect([...storedCells(cells)]).toEqual(retained);
    pauses++;
    step = plan.next();
  }
  expect(pauses).toBeGreaterThan(5);
  expect(logicalStorageData(step.value)).toEqual(logicalStorageData(prepareRowCellPermutation(...args())));
  for (let row = 0; row < 400; row++) expect(readStoredCell(step.value.cells, row, 1)).toEqual({present: true,
    value: {content: {kind: "formula", formula: `=A${row + 1}+$C$1`}, note: {author: "Ada", text: String(399 - row)}}});
  const restored = prepareRowCellPermutation(step.value.cells, args()[1], args()[2], createCalculationBudget(resolveCalculationLimits()));
  expect(logicalStorageData(restored.cells)).toEqual(logicalStorageData(cells));
  expect(Object.isFrozen(step.value.changes)).toBe(true);
});
