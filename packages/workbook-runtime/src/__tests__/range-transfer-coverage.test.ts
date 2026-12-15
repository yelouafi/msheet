import {expect, it} from "vitest";
import {getCopiedRuleRanges, getRemainingRuleRanges} from "../features/range-transfer-coverage";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import type {CellRange} from "@msheet/core/types";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const grid = {rows: 20, cols: 20};
const range = (top: number, left: number, bottom: number, right: number) => ({start: {row: top, col: left}, end: {row: bottom, col: right}});
const bounds = {topLeft: {row: 2, col: 2}, bottomRight: {row: 4, col: 4}};
const contains = (ranges: readonly CellRange[], row: number, col: number) => ranges.some(r => row >= Math.min(r.start.row, r.end.row)
  && row <= Math.max(r.start.row, r.end.row) && col >= Math.min(r.start.col, r.end.col) && col <= Math.max(r.start.col, r.end.col));
it("clips overlapping source ranges, translates their union, and retains destination outside pieces", () => {
  const ranges = [range(0, 0, 6, 6), range(3, 3, 5, 5)];
  expect(getCopiedRuleRanges(ranges, grid, grid, bounds, {row: 10, col: 8}, budget())).toEqual([range(10, 8, 12, 10)]);
  const remaining = getRemainingRuleRanges(ranges, grid, bounds, budget());
  for (let row = 0; row < 8; row++) for (let col = 0; col < 8; col++)
    expect(contains(remaining, row, col)).toBe(row <= 6 && col <= 6 && !(row >= 2 && row <= 4 && col >= 2 && col <= 4));
  expect(Object.isFrozen(remaining)).toBe(true);
});
it("matches independent membership across reversed ranges, holes and overlap", () => {
  let seed = 31;
  const random = () => {seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0; return Math.floor(seed / 0x100000000 * 8);};
  for (let sample = 0; sample < 25; sample++) {
    const ranges = Array.from({length: 5}, () => range(random(), random(), random(), random()));
    const copy = getCopiedRuleRanges(ranges, grid, grid, bounds, {row: 8, col: 9}, budget());
    const remainder = getRemainingRuleRanges(ranges, grid, bounds, budget());
    for (let row = 0; row < 8; row++) for (let col = 0; col < 8; col++) {
      const selected = row >= 2 && row <= 4 && col >= 2 && col <= 4;
      expect(contains(remainder, row, col)).toBe(contains(ranges, row, col) && !selected);
      if (selected) expect(contains(copy, row + 6, col + 7)).toBe(contains(ranges, row, col));
    }
  }
});
it("handles huge rectangles without enumerating their cells and rejects invalid coverage", () => {
  const large = {rows: 1000000, cols: 16384};
  const all = {topLeft: {row: 0, col: 0}, bottomRight: {row: 999999, col: 16383}};
  expect(getCopiedRuleRanges([range(0, 0, 999999, 16383)], large, large, all, {row: 0, col: 0},
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 1, maxMaterializedCells: 4})))).toEqual([range(0, 0, 999999, 16383)]);
  expect(() => getRemainingRuleRanges([{...range(0, 0, 1, 1), sheet: "Other"}], grid, bounds, budget())).toThrow("local");
  expect(() => getRemainingRuleRanges([range(0, 0, 1048576, 1)], grid, bounds, budget())).toThrow("inside");
});
