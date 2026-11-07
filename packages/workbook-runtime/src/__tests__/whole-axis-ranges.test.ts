import {expect, it} from "vitest";
import {resolveWholeAxisRanges} from "../features/whole-axis-ranges";
import {createCalculationBudget, DEFAULT_CALCULATION_LIMITS} from "../model/calculation-limits";
const budget = () => createCalculationBudget(DEFAULT_CALCULATION_LIMITS);
const area = (row: number, col: number, endRow: number, endCol: number) => ({start: {row, col}, end: {row: endRow, col: endCol}});
it("clips cells, drops empty clips and merges each sorted whole-axis union", () => {
  expect(resolveWholeAxisRanges([area(5, 0, 7, 16383), area(2, 0, 4, 16383), area(500, 0, 500, 16383),
    area(0, 5, 1048575, 6), area(0, 2, 1048575, 4), area(9, 9, 8, 8)], {rows: 100, cols: 26}, budget()))
    .toEqual({partialRanges: [area(9, 9, 8, 8)], cellRanges: [area(5, 0, 7, 25), area(2, 0, 4, 25), area(0, 5, 99, 6), area(0, 2, 99, 4), area(8, 8, 9, 9)],
      wholeRows: [{start: 2, end: 7}, {start: 500, end: 500}], wholeColumns: [{start: 2, end: 6}], wholeSheet: false});
  expect(resolveWholeAxisRanges([area(0, 0, 1048575, 16383)], {rows: 100, cols: 26}, budget()))
    .toEqual({partialRanges: [], cellRanges: [area(0, 0, 99, 25)], wholeRows: [], wholeColumns: [], wholeSheet: true});
});
it.each([area(-1, 0, 1, 16383), area(0, 0, 1048576, 2), area(0, 0, 1, 16384), area(0, 0, 100, 2),
  area(0, 26, 1, 26), area(0.5, 0, 1, 2)])("rejects invalid non-sentinel coverage %j", range => {
  expect(() => resolveWholeAxisRanges([range], {rows: 100, cols: 26}, budget())).toThrow("Cell ranges must be local and inside the worksheet.");
});
