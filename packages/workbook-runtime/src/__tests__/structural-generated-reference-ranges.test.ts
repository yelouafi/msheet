import { expect, it } from "vitest";
import { projectStructuralGeneratedReferenceRanges as project } from "../features/structural-generated-reference-ranges";
import { AxisSplice } from "../internal/axis-splice";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const rect = (top: number, left: number, bottom = top, right = left) => ({start: {row: top, col: left}, end: {row: bottom, col: right}});
it("retains references to generated rows deleted from the worksheet", () => {
  const region = {id: "pivot", range: rect(4, 1, 7, 2), destination: {row: 4, col: 1}};
  expect(project(rect(5, 1, 6, 2), [region], "row", new AxisSplice("delete", 20, 5, 2), budget())).toEqual([rect(5, 1, 6, 2)]);
  expect(project(rect(5, 0, 6, 0), [region], "row", new AxisSplice("delete", 20, 5, 2), budget())).toEqual([]);
});
it("preserves disjoint mixed ownership without filling the intervening worksheet gap", () => {
  const region = {id: "pivot", range: rect(4, 1, 7, 2), destination: {row: 4, col: 1}};
  expect(project(rect(5, 1, 8, 1), [region], "row", new AxisSplice("insert", 20, 5, 3), budget()))
    .toEqual([rect(5, 1, 7, 1), rect(11, 1)]);
});
it("matches per-cell ownership for mixed deletion ranges", () => {
  const regions = [{id: "a", range: rect(2, 1, 4, 2), destination: {row: 2, col: 1}},
    {id: "b", range: rect(6, 3, 7, 4), destination: {row: 4, col: 3}}];
  const splice = new AxisSplice("delete", 12, 3, 2), input = rect(1, 0, 8, 5);
  const expected = new Set<string>();
  for (let row = 1; row <= 8; row++) for (let col = 0; col <= 5; col++) {
    const owner = regions.find(region => row >= region.range.start.row && row <= region.range.end.row && col >= region.range.start.col && col <= region.range.end.col);
    const next = owner ? row + owner.destination.row - owner.range.start.row : splice.mapIndex(row);
    if (next !== null) expected.add(`${next}:${col}`);
  }
  const actual = new Set<string>();
  for (const piece of project(input, regions, "row", splice, budget()))
    for (let row = piece.start.row; row <= piece.end.row; row++) for (let col = piece.start.col; col <= piece.end.col; col++) actual.add(`${row}:${col}`);
  expect(actual).toEqual(expected);
});
it("keeps huge generated rectangles compact and rejects ambiguous ownership", () => {
  const region = {id: "pivot", range: rect(0, 0, 999999999, 999999999), destination: {row: 0, col: 2}};
  const limited = createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 20, maxDependencyEdges: 100}));
  expect(project(region.range, [region], "col", new AxisSplice("insert", 1000000000, 0, 2), limited)).toEqual([rect(0, 2, 999999999, 1000000001)]);
  expect(() => project(rect(0, 0), [region, {...region, id: "other"}], "row", new AxisSplice("delete", 20, 1, 1), budget())).toThrow("Overlapping");
  expect(() => project(rect(0, 0), [{...region, destination: {row: Number.MAX_SAFE_INTEGER - 1, col: 0}}], "row", new AxisSplice("delete", 20, 1, 1), budget())).toThrow("coordinate");
});
