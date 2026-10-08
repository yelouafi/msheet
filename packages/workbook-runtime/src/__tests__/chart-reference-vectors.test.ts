import { expect, it, vi } from "vitest";
import { createWorkbookRuntime } from "../index";
import { readChartReferenceVectors } from "../features/chart-reference-vectors";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const limits = resolveCalculationLimits();
const range = (row: number, end = row, col = 0) => ({start: {row, col}, end: {row: end, col}});
it("preserves blank/error positions and repeated split references before series alignment", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {}), sheetId = "sheet-1";
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "1"}, {row: 2, col: 0, input: "=1/0"},
    {row: 3, col: 0, input: "999"}, {row: 5, col: 0, input: "6"}, {row: 0, col: 1, input: "10"}, {row: 1, col: 1, input: "20"}]});
  const snapshot = runtime.snapshot();
  const vectors = readChartReferenceVectors([{sheetId, areas: [range(0, 2), range(5), range(0)]}, {sheetId, range: range(0, 1, 1)}],
    limits, createCalculationBudget(limits), snapshot.referenceCells);
  expect(vectors[0].map(point => point.numericValue)).toEqual([1, null, null, 6, 1]);
  expect(vectors[0].map(point => point.index)).toEqual([0, 1, 2, 3, 4]);
  expect(vectors[0].map(point => point.row)).toEqual([0, 1, 2, 5, 0]);
  expect(vectors[1].map(point => point.numericValue)).toEqual([10, 20]);
  expect(vectors[0][2].cell?.value).toMatchObject({kind: "error", type: "#DIV/0!"});
  expect(Object.isFrozen(vectors[0][2])).toBe(true);
});

it("rejects invalid vector shapes and aggregate exhaustion before reading cells", () => {
  const read = vi.fn(() => []);
  expect(() => readChartReferenceVectors([{sheetId: "s", range: range(0)}, {sheetId: "s", range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}}],
    limits, createCalculationBudget(limits), read)).toThrow("one-dimensional");
  const small = resolveCalculationLimits({maxArrayCells: 3});
  expect(() => readChartReferenceVectors([{sheetId: "s", areas: [range(0, 1), range(4, 5)]}], small, createCalculationBudget(small), read)).toThrow("maxArrayCells");
  expect(read).not.toHaveBeenCalled();
});

it("fails on truncated or displaced reads instead of silently shifting point alignment", () => {
  const reference = {sheetId: "s", range: range(0)};
  expect(() => readChartReferenceVectors([reference], limits, createCalculationBudget(limits), () => [])).toThrow("Incomplete");
  expect(() => readChartReferenceVectors([reference], limits, createCalculationBudget(limits), () => [{...reference, cells: [{row: 1, col: 0, cell: null}]}]))
    .toThrow("Misaligned");
});
