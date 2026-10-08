import {expect, it} from "vitest";
import {prepareClearContent, SpillClearError} from "../features/clear-content";
import {CellEditor} from "../internal/cell-store";
import {createCalculationBudget, DEFAULT_CALCULATION_LIMITS} from "../model/calculation-limits";
import type {CalculatedCell} from "../model/workbook";

function spill() {
  const cells = new CellEditor<CalculatedCell>(null);
  cells.set(0, 0, {value: null, spill: {kind: "anchor", height: 2, width: 2}});
  for (const [row, col] of [[0, 1], [1, 0], [1, 1]]) cells.set(row, col, {value: null, spill: {kind: "child", anchor: {row: 0, col: 0}}});
  return cells.finish().cells;
}
const targets = [{row: 9, col: 9}, {row: 1, col: 1}, {row: 0, col: 0}, {row: 0, col: 1}, {row: 1, col: 0}];

it("checks one complete spill footprint even when a child precedes its anchor", () => {
  const budget = createCalculationBudget(DEFAULT_CALCULATION_LIMITS);
  expect(prepareClearContent(targets, spill(), budget)).toEqual([{row: 9, col: 9, input: ""}, {row: 0, col: 0, input: ""}]);
  expect(DEFAULT_CALCULATION_LIMITS.maxCellReads - budget.remaining("maxCellReads")).toBe(10);
  expect(DEFAULT_CALCULATION_LIMITS.maxMaterializedCells - budget.remaining("maxMaterializedCells")).toBe(8);
});

it("rejects a late spill child when any footprint coordinate is missing", () => {
  const budget = createCalculationBudget(DEFAULT_CALCULATION_LIMITS);
  expect(() => prepareClearContent(targets.slice(0, -1), spill(), budget)).toThrow(SpillClearError);
});

it("preserves literal-target charges and rejects the selection budget before any reads", () => {
  const literalTargets = [{row: 3, col: 4}, {row: 5, col: 6}];
  const budget = createCalculationBudget(DEFAULT_CALCULATION_LIMITS);
  expect(prepareClearContent(literalTargets, null, budget)).toEqual(literalTargets.map(target => ({...target, input: ""})));
  expect(DEFAULT_CALCULATION_LIMITS.maxCellReads - budget.remaining("maxCellReads")).toBe(2);
  expect(DEFAULT_CALCULATION_LIMITS.maxMaterializedCells - budget.remaining("maxMaterializedCells")).toBe(4);
  const limited = createCalculationBudget({...DEFAULT_CALCULATION_LIMITS, maxMaterializedCells: 1});
  expect(() => prepareClearContent(literalTargets, null, limited)).toThrow("maxMaterializedCells");
  expect(limited.remaining("maxCellReads")).toBe(DEFAULT_CALCULATION_LIMITS.maxCellReads);
});
