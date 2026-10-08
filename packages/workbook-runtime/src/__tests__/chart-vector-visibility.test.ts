import { expect, it, vi } from "vitest";
import { createWorkbookRuntime } from "../index";
import { readChartReferenceVectors } from "../features/chart-reference-vectors";
import { projectChartVectorVisibility } from "../features/chart-vector-visibility";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const limits = resolveCalculationLimits(), budget = () => createCalculationBudget(limits);
const exclude = {includeFilteredRows: false, includeHiddenRows: false, includeHiddenColumns: false};
const clear = {isRowFiltered: () => false, isRowHidden: () => false, isColumnHidden: () => false};
const vector = (sheetId: string, length: number) => Array.from({length}, (_, index) => ({sheetId, index, row: index, col: 0, cell: null, numericValue: index}));

it("intersects visibility by source position across related fields and preserves blank slots", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "X"});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "1"}, {row: 5, col: 0, input: "6"}]});
  const snapshot = runtime.snapshot();
  const range = (row: number, end = row) => ({start: {row, col: 0}, end: {row: end, col: 0}});
  const vectors = readChartReferenceVectors([{sheetId: "sheet-1", areas: [range(0, 1), range(5)]},
    {sheetId: "sheet-2", range: range(0, 2)}], limits, budget(), snapshot.referenceCells);
  const projected = projectChartVectorVisibility(vectors, exclude, {...clear, isRowHidden: (id, row) => id === "sheet-2" && row === 0}, budget());
  expect(projected.map(points => points.map(point => point.index))).toEqual([[1, 2], [1, 2]]);
  expect(projected[0].map(point => point.numericValue)).toEqual([null, 6]);
  expect(vectors[0].map(point => point.index)).toEqual([0, 1, 2]);
  expect(Object.isFrozen(projected[0])).toBe(true);
});

it("honors each inclusion option and combines filtered rows with hidden axes", () => {
  const vectors = [vector("y", 4), vector("x", 4)];
  const queries = {isRowFiltered: (_id: string, row: number) => row === 0,
    isRowHidden: (_id: string, row: number) => row === 1,
    isColumnHidden: (id: string) => id === "x"};
  expect(projectChartVectorVisibility(vectors, exclude, queries, budget())).toEqual([[], []]);
  expect(projectChartVectorVisibility(vectors, {...exclude, includeHiddenColumns: true}, queries, budget())[0].map(point => point.index)).toEqual([2, 3]);
  expect(projectChartVectorVisibility(vectors, {...exclude, includeHiddenColumns: true, includeFilteredRows: true}, queries, budget())[0].map(point => point.index)).toEqual([0, 2, 3]);
  const unused = {isRowFiltered: vi.fn(), isRowHidden: vi.fn(), isColumnHidden: vi.fn()};
  expect(projectChartVectorVisibility(vectors, {includeHiddenColumns: true, includeFilteredRows: true, includeHiddenRows: true}, unused, budget())).toEqual(vectors);
  expect(projectChartVectorVisibility(vectors, {}, unused, budget())).toEqual(vectors);
  for (const query of Object.values(unused)) expect(query).not.toHaveBeenCalled();
});

it("keeps different-length masks separate and rejects already-projected positions", () => {
  const vectors = [vector("long", 3), vector("short", 2)];
  const projected = projectChartVectorVisibility(vectors, exclude, {...clear, isRowFiltered: id => id === "short"}, budget());
  expect(projected[0]).toEqual(vectors[0]); expect(projected[1]).toEqual([]);
  expect(() => projectChartVectorVisibility([[{...vectors[0][1]}]], exclude, clear, budget())).toThrow("unprojected");
  expect(() => projectChartVectorVisibility(vectors, exclude, clear, createCalculationBudget(resolveCalculationLimits({maxCellReads: 1})))).toThrow("Calculation limit");
  expect(vectors[0]).toHaveLength(3);
});

it("shares owned unfiltered vectors while retaining validation and caller isolation", async () => {
  const {ownData} = await import("../internal/owned-data");
  const input = ownData([vector("s", 3)]);
  expect(projectChartVectorVisibility(input, {}, clear, budget())).toBe(input);
  expect(() => projectChartVectorVisibility([[{...input[0][0], index: 1}]], {}, clear, budget())).toThrow("unprojected");
  expect(() => projectChartVectorVisibility([[{...input[0][0], sheetId: null}]], {}, clear, budget())).toThrow("Incomplete");
  expect(() => projectChartVectorVisibility(input, {}, clear, createCalculationBudget(resolveCalculationLimits({maxCellReads: 1})))).toThrow("maxCellReads");
  const raw = [vector("s", 2)], captured = projectChartVectorVisibility(raw, {}, clear, budget());
  raw[0][0].numericValue = 99;
  expect(captured[0][0].numericValue).toBe(0);
  expect(Object.isFrozen(captured[0])).toBe(true);
});
