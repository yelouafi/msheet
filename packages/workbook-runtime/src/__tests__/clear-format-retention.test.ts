import {expect, it} from "vitest";
import {retainClearedCellFormats} from "../features/clear-content";
import {CellEditor, readStoredCell} from "../internal/cell-store";
import {createCalculationBudget, DEFAULT_CALCULATION_LIMITS} from "../model/calculation-limits";
import type {AuthoredCell} from "../model/workbook";

it("restores only original formats while retaining cleared metadata and budget charges", () => {
  const before = new CellEditor<AuthoredCell>(null);
  const empty = {kind: "literal" as const, input: "", value: null};
  before.set(0, 0, {content: empty, format: {bold: true}});
  before.set(1, 0, {content: empty});
  const after = new CellEditor<AuthoredCell>(null);
  after.set(0, 0, {content: empty, note: {author: "", text: "retain"}});
  after.set(1, 0, {content: empty, format: {italic: true}});
  const original = before.finish().cells, cleared = after.finish().cells;
  const budget = createCalculationBudget(DEFAULT_CALCULATION_LIMITS);
  const writes = [0, 1, 2].map(row => ({row, col: 0, input: ""}));
  const restored = retainClearedCellFormats(original, cleared, writes, budget);
  expect(readStoredCell(restored, 0, 0)).toEqual({present: true,
    value: {content: empty, format: {bold: true}, note: {author: "", text: "retain"}}});
  expect(readStoredCell(restored, 1, 0)).toEqual(readStoredCell(cleared, 1, 0));
  expect(readStoredCell(restored, 2, 0)).toEqual({present: false});
  expect(readStoredCell(cleared, 0, 0)).toEqual({present: true,
    value: {content: empty, note: {author: "", text: "retain"}}});
  expect(DEFAULT_CALCULATION_LIMITS.maxCellReads - budget.remaining("maxCellReads")).toBe(6);
  expect(DEFAULT_CALCULATION_LIMITS.maxMaterializedCells - budget.remaining("maxMaterializedCells")).toBe(1);
  expect(retainClearedCellFormats(original, restored, writes, createCalculationBudget(DEFAULT_CALCULATION_LIMITS))).toBe(restored);
});
