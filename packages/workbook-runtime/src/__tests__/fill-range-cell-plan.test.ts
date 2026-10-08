import {expect, it} from "vitest";
import {fillRangeCells, planFillRangeCells} from "../features/fill-range-cells";
import {CellEditor, readStoredCell, storedCells} from "../internal/cell-store";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {createEmptyWorkbook} from "../model/create-workbook";
import type {AuthoredCell} from "../model/workbook";

it.each(["copy", "series"] as const)("pauses %s fills with original cells and exact transfer coverage intact", kind => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(0, 0, {content: {kind: "formula", formula: "=B1+$C$1"}, format: {bold: true}});
  for (let row = 1; row <= 400; row++) editor.set(row, 0, {content: {kind: "literal", input: "keep", value: "keep"}});
  const cells = editor.finish().cells, retained = [...storedCells(cells)];
  const fill = kind === "copy" ? {kind: "copy" as const} : {kind: "series" as const,
    settings: createEmptyWorkbook().document.settings, options: {seriesType: "number" as const, step: 1, stopValue: 250},
    readSeed: () => ({input: "1", numericValue: 1})};
  const args = () => [{cells, name: "Sheet1", rows: 500, cols: 4},
    {start: {row: 0, col: 0}, end: {row: 400, col: 0}}, "down", fill,
    createCalculationBudget(resolveCalculationLimits())] as const;
  const plan = planFillRangeCells(...args());
  let step = plan.next(), pauses = 0;
  while (!step.done) {
    expect(step.value).toBeUndefined();
    expect([...storedCells(cells)]).toEqual(retained);
    pauses++;
    step = plan.next();
  }
  expect(pauses).toBeGreaterThan(1);
  expect(step.value).toEqual(fillRangeCells(...args()));
  expect(step.value.transferRanges).toEqual([{topLeft: {row: 1, col: 0}, bottomRight: {row: kind === "copy" ? 400 : 249, col: 0}}]);
  expect(Object.isFrozen(step.value.transferRanges[0].bottomRight)).toBe(true);
  if (kind === "copy") expect(readStoredCell(step.value.cells, 400, 0)).toMatchObject({present: true,
    value: {content: {kind: "formula", formula: "=B401+$C$1"}, format: {bold: true}}});
  else {
    expect(readStoredCell(step.value.cells, 249, 0)).toMatchObject({present: true, value: {content: {value: {kind: "number", value: 250}}}});
    expect(readStoredCell(step.value.cells, 250, 0)).toEqual(readStoredCell(cells, 250, 0));
  }
});
