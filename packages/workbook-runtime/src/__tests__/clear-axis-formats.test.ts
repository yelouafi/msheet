import {expect, it} from "vitest";
import {prepareClearAxisFormats} from "../features/clear-axis-formats";
import type {WholeAxisRanges} from "../features/whole-axis-ranges";
import {CalculationLimitError, createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";

const grid = {rows: 100, cols: 26};
const ranges: WholeAxisRanges = {
  partialRanges: [], cellRanges: [{start: {row: 0, col: 2}, end: {row: 99, col: 2}}],
  wholeRows: [], wholeColumns: [{start: 2, end: 2}], wholeSheet: false,
};

it("precharges the outside-grid rectangle before enumerating its 900 coordinates", () => {
  const source = {cells: null, rowFormats: [{start: 0, end: 999, format: {bold: true}}]};
  expect(() => prepareClearAxisFormats(source, ranges, grid,
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 500}))))
    .toThrow(new CalculationLimitError("maxMaterializedCells"));
  const prepared = prepareClearAxisFormats(source, ranges, grid,
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 900})));
  expect(prepared.outsideGrid).toHaveLength(900);
  expect(prepared).toEqual({
    rowFormats: [{start: 0, end: 999, format: {bold: true}}], columnFormats: undefined, removesProtection: false,
    outsideGrid: Array.from({length: 900}, (_, index) => ({row: 100 + index, col: 2})),
  });
});

it("charges both outside-grid run by column visits after the two axis-clear steps", () => {
  const source = {
    cells: null,
    columnFormats: [{start: 2, end: 2, format: {bold: true}}],
    rowFormats: [{start: 500, end: 500, format: {bold: true}}, {start: 700, end: 700, format: {italic: true}}],
  };
  // Column clearing visits one run and its overlapping interval (2 steps).
  // Rows have no clear intervals; only their two candidate visits add steps (total 4).
  expect(() => prepareClearAxisFormats(source, ranges, grid,
    createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 3}))))
    .toThrow(new CalculationLimitError("maxExpressionSteps"));
  const prepared = prepareClearAxisFormats(source, ranges, grid,
    createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 4})));
  expect(prepared.outsideGrid).toHaveLength(2);
  expect(prepared).toEqual({
    rowFormats: [{start: 500, end: 500, format: {bold: true}}, {start: 700, end: 700, format: {italic: true}}],
    columnFormats: undefined, removesProtection: false, outsideGrid: [{row: 500, col: 2}, {row: 700, col: 2}],
  });
});
