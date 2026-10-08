import {expect, it} from "vitest";
import {createChartMatrixAreas} from "../features/chart-matrix-areas";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());

it("reads a large contiguous matrix through one exact rectangle", () => {
  expect(createChartMatrixAreas("sheet-1", Array.from({length: 10000}, (_, index) => index), [0, 1, 2], budget())).toEqual([
    {sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 9999, col: 2}}},
  ]);
});

it("preserves the exact cell multiset of gapped, reordered and repeated axes", () => {
  for (const rows of [[0, 1, 8, 9], [8, 9, 0, 1], [0, 1, 1, 2], []]) for (const columns of [[0, 1, 5], [5, 1, 0], [0, 0, 1], []]) {
    const areas = createChartMatrixAreas("s", rows, columns, budget()), actual: string[] = [];
    for (const {range} of areas) for (let row = range.start.row; row <= range.end.row; row++)
      for (let col = range.start.col; col <= range.end.col; col++) actual.push(`${row}:${col}`);
    expect(actual.sort()).toEqual(rows.flatMap(row => columns.map(col => `${row}:${col}`)).sort());
  }
});

it("charges span planning and rectangle allocation to the caller's budget", () => {
  expect(() => createChartMatrixAreas("s", [0, 2], [1, 3], createCalculationBudget(resolveCalculationLimits({maxCellReads: 2})))).toThrow("maxCellReads");
  expect(() => createChartMatrixAreas("s", [0, 2], [1, 3], createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 5})))).toThrow("maxMaterializedCells");
});
