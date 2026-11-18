import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { prepareRowSortPlan } from "../features/row-sort-plan";
import { prepareRowCellPermutation } from "../features/row-cell-permutation";
import { CellEditor, readStoredCell, storedCells } from "../internal/cell-store";
import type { AuthoredCell } from "../model/workbook";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const bounds = {topLeft: {row: 1, col: 0}, bottomRight: {row: 3, col: 2}};

it("applies a captured sort order without overwriting sources and translates moved formulas", async () => {
  const runtime = new WorkbookRuntime({}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "Header"}, {row: 1, col: 0, input: "3"}, {row: 2, col: 0, input: "1"}, {row: 3, col: 0, input: "2"},
    {row: 1, col: 1, input: "=A2+$A$1+A$1+$A2"}, {row: 2, col: 1, input: "=A3"}, {row: 3, col: 1, input: "=A4"},
    {row: 1, col: 2, input: "Only here"}, {row: 1, col: 3, input: "Outside"},
  ]});
  const state = runtime.read().state, cells = state.document.sheets["sheet-1"].cells;
  const plan = prepareRowSortPlan({range: {start: bounds.topLeft, end: bounds.bottomRight}, grid: {rows: 10, cols: 10}, keys: [{kind: "value", col: 0, order: "asc"}], visibleRows: [1, 2, 3], locale: "en",
    cells, calculated: state.calculation.cells["sheet-1"]}, budget());
  const moved = prepareRowCellPermutation(cells, plan.bounds, plan.sourceRows, budget());
  const at = (row: number, col: number) => readStoredCell<AuthoredCell>(moved.cells, row, col);
  expect(at(1, 0)).toMatchObject({value: {content: {input: "1"}}});
  expect(at(3, 1)).toMatchObject({value: {content: {formula: "=A4+$A$1+A$1+$A4"}}});
  expect(at(1, 2).present).toBe(false); expect(at(3, 2)).toMatchObject({value: {content: {input: "Only here"}}});
  expect(at(0, 0)).toMatchObject({value: {content: {input: "Header"}}});
  expect(at(1, 3)).toMatchObject({value: {content: {input: "Outside"}}});
  expect(readStoredCell<AuthoredCell>(cells, 1, 0)).toMatchObject({value: {content: {input: "3"}}});
  expect(runtime.read().state).toBe(state);
  const inverse = prepareRowCellPermutation(moved.cells, bounds, [3, 1, 2], budget());
  expect([...storedCells(inverse.cells)]).toEqual([...storedCells(cells)]);
});

it("preserves formatting, links, notes and comment threads as owned cell data", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(1, 1, {content: {kind: "literal", input: "Value", value: "Value"}, format: {bold: true}, hyperlink: {kind: "external", target: "https://example.com"},
    note: {author: "Ada", text: "Note"}, commentThread: {persons: [], comments: []}});
  const cells = editor.finish().cells;
  const moved = prepareRowCellPermutation(cells, bounds, [3, 2, 1], budget());
  const old = readStoredCell<AuthoredCell>(cells, 1, 1), next = readStoredCell<AuthoredCell>(moved.cells, 3, 1);
  if (!old.present || !next.present) throw new Error("Expected cell metadata");
  expect(next.value).toBe(old.value);
  expect(readStoredCell(moved.cells, 1, 1).present).toBe(false);
});

it("does not enumerate empty columns in very wide sparse ranges", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(0, 16383, {content: {kind: "literal", input: "Far", value: "Far"}});
  const cells = editor.finish().cells;
  const moved = prepareRowCellPermutation(cells, {topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 16384}}, [1, 0],
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 2, maxMaterializedCells: 3})));
  expect(readStoredCell(moved.cells, 1, 16383)).toMatchObject({value: {content: {input: "Far"}}});
});

it("validates permutations and discards budget failures without mutating source cells", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(1, 0, {content: {kind: "literal", input: "A", value: "A"}});
  const cells = editor.finish().cells;
  for (const rows of [[1, 1, 3], [1, 2], [1, 2, 4], [1, 2, 2.5]]) expect(() => prepareRowCellPermutation(cells, bounds, rows, budget())).toThrow();
  expect(() => prepareRowCellPermutation(cells, bounds, [3, 2, 1], createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 3})))).toThrow();
  expect(readStoredCell(cells, 1, 0)).toMatchObject({value: {content: {input: "A"}}});
  const unchanged = prepareRowCellPermutation(cells, bounds, [1, 2, 3], budget());
  expect(unchanged.cells).toBe(cells); expect(unchanged.changes).toEqual([]);
});
