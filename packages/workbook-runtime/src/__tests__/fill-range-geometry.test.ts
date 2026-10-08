import {expect, it} from "vitest";
import {prepareFillRangeGeometry, readFillSourceCoordinate} from "../features/fill-range-geometry";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const range = {start: {row: 2, col: 3}, end: {row: 6, col: 8}}, grid = {rows: 10, cols: 10};
it.each([
  {direction: "down" as const, target: {row: 5, col: 7}, source: {row: 2, col: 7}, distance: 3},
  {direction: "up" as const, target: {row: 3, col: 7}, source: {row: 6, col: 7}, distance: 3},
  {direction: "right" as const, target: {row: 5, col: 7}, source: {row: 5, col: 3}, distance: 4},
  {direction: "left" as const, target: {row: 5, col: 4}, source: {row: 5, col: 8}, distance: 4},
])("preserves independent lanes and positive series distances for $direction", ({direction, target, source, distance}) => {
  const plan = prepareFillRangeGeometry(range, direction, grid, budget());
  expect(readFillSourceCoordinate(plan, target, budget())).toEqual({source, distance});
  expect(prepareFillRangeGeometry({start: range.end, end: range.start}, direction, grid, budget())).toEqual(plan);
  expect(() => readFillSourceCoordinate(plan, source, budget())).toThrow("outside");
});
it("represents source-only selections as no-op geometry and rejects invalid targets", () => {
  const row = {start: {row: 2, col: 3}, end: {row: 2, col: 8}};
  expect(prepareFillRangeGeometry(row, "down", grid, budget()).target).toBeNull();
  expect(prepareFillRangeGeometry(row, "up", grid, budget()).target).toBeNull();
  const plan = prepareFillRangeGeometry(row, "right", grid, budget());
  expect(plan.target).toEqual({topLeft: {row: 2, col: 4}, bottomRight: {row: 2, col: 8}});
  for (const target of [{row: 1, col: 5}, {row: 2, col: 9}, {row: NaN, col: 5}, {row: 2.5, col: 5}])
    expect(() => readFillSourceCoordinate(plan, target, budget())).toThrow("outside");
  expect(() => prepareFillRangeGeometry(range, "down", {rows: 6, cols: 10}, budget())).toThrow("outside");
});
it("keeps million-row plans bounded and owns all supplied coordinates", () => {
  const source = {start: {row: 0, col: 0}, end: {row: 999999, col: 5}};
  const work = createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 2, maxCellReads: 1}));
  const plan = prepareFillRangeGeometry(source, "down", {rows: 1000000, cols: 6}, work);
  source.start.row = 99; source.end.col = 0;
  expect(readFillSourceCoordinate(plan, {row: 999999, col: 5}, work)).toEqual({source: {row: 0, col: 5}, distance: 999999});
  expect(() => readFillSourceCoordinate(plan, {row: 1, col: 1}, work)).toThrow("maxMaterializedCells");
});
