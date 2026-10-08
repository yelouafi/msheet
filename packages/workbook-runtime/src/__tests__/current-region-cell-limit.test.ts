import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";
const sheetId = "sheet-1";
it("returns exact regions at the limit and never exposes a truncated source beyond it", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 1, col: 1, input: "A"}, {row: 2, col: 1, input: "0"}, {row: 3, col: 1, input: "FALSE"}, {row: 1, col: 2, input: "B"},
    ]});
    const before = runtime.snapshot();
    const exact = before.currentRegionWithinCellLimit(sheetId, {row: 2, col: 2}, 6);
    expect(exact).toEqual({range: {start: {row: 1, col: 1}, end: {row: 3, col: 2}}, exceededCellLimit: false});
    expect(Object.isFrozen(exact.range?.end)).toBe(true);
    expect(before.currentRegionWithinCellLimit(sheetId, {row: 2, col: 2}, 5)).toEqual({range: null, exceededCellLimit: true,
      partialRange: {start: {row: 1, col: 1}, end: {row: 3, col: 2}}});
    expect(before.currentRegionWithinCellLimit(sheetId, {row: 8, col: 8}, 1)).toEqual({range: null, exceededCellLimit: false});
    expect(before.currentRegion(sheetId, {row: 2, col: 2})).toEqual(exact.range);
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("stops at the area boundary before reading the rest of a long connected column", async () => {
  const {CellEditor} = await import("../internal/cell-store");
  const {readCurrentRegion, CurrentRegionCellLimitError} = await import("../read-current-region");
  const {createCalculationBudget, DEFAULT_CALCULATION_LIMITS} = await import("../model/calculation-limits");
  const editor = new CellEditor<import("../model/workbook").AuthoredCell>(null);
  for (let row = 0; row < 999; row++) editor.set(row, 0, {content: {kind: "literal", input: "x", value: "x"}});
  const source = {cells: editor.finish().cells, calculated: null}, grid = {rows: 1000, cols: 2};
  const budget = () => createCalculationBudget({...DEFAULT_CALCULATION_LIMITS, maxCellReads: 100});
  const bounded = budget();
  expect(() => readCurrentRegion(source, {row: 0, col: 0}, grid, bounded, 5)).toThrow(CurrentRegionCellLimitError);
  expect(bounded.remaining("maxCellReads")).toBe(95);
  expect(() => readCurrentRegion(source, {row: 0, col: 0}, grid, budget())).toThrow("maxCellReads");
  const runtime = createWorkbookRuntime({rows: 10, cols: 2}, () => {});
  try {
    for (const invalid of [0, -1, 0.5, Infinity, NaN]) expect(() => runtime.snapshot().currentRegionWithinCellLimit(sheetId, {row: 0, col: 0}, invalid)).toThrow("positive");
  } finally {runtime.dispose();}
});
