import { expect, it } from "vitest";
import { CellEditor, readStoredCell, storedCells } from "../internal/cell-store";
import type { AuthoredCell } from "../model/workbook";
import { AxisSplice } from "../internal/axis-splice";
import { prepareStructuralHyperlinks } from "../features/structural-hyperlinks";
import { prepareStructuralCellPositions } from "../features/structural-cell-positions";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const literal = {kind: "literal" as const, input: "Link", value: "Link"};
const range = (start: number, end: number) => ({start: {row: start, col: 0}, end: {row: end, col: 2}});

it("rewrites cross-sheet range targets and removes fully deleted links without losing cell metadata", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(0, 0, {content: literal, hyperlink: {kind: "range", sheetId: "target", range: range(0, 5), display: "Label", tooltip: "Tip"}});
  editor.set(1, 0, {content: literal, format: {bold: true}, note: {author: "A", text: "Keep"}, hyperlink: {kind: "range", sheetId: "target", range: range(1, 2)}});
  editor.set(2, 0, {content: literal, hyperlink: {kind: "range", sheetId: "other", range: range(1, 2)}});
  editor.set(3, 0, {content: literal, hyperlink: {kind: "external", target: "https://example.com"}});
  editor.set(4, 0, {content: literal, hyperlink: {kind: "namedRange", name: "Rate"}});
  const cells = editor.finish().cells, captured = [...storedCells(cells)];
  const result = prepareStructuralHyperlinks(cells, "target", "row", new AxisSplice("delete", 10, 1, 2), budget());
  expect(readStoredCell(result.cells, 0, 0)).toMatchObject({value: {hyperlink: {range: range(0, 3), display: "Label", tooltip: "Tip"}}});
  const cleared = readStoredCell<AuthoredCell>(result.cells, 1, 0);
  expect(cleared).toMatchObject({value: {content: literal, format: {bold: true}, note: {text: "Keep"}}});
  if (!cleared.present) throw new Error("Expected retained cell");
  expect(cleared.value.hyperlink).toBeUndefined();
  expect(result.changes.map(change => change.row)).toEqual([0, 1]);
  for (const row of [2, 3, 4]) expect(readStoredCell(result.cells, row, 0)).toEqual(readStoredCell(cells, row, 0));
  expect([...storedCells(cells)]).toEqual(captured);
});

it("composes host relocation with target insertion without translating the target twice", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(2, 0, {content: literal, hyperlink: {kind: "range", sheetId: "s", range: range(2, 4)}});
  const original = editor.finish().cells, splice = new AxisSplice("insert", 10, 1, 2);
  const relocated = prepareStructuralCellPositions(original, "row", splice, budget());
  const result = prepareStructuralHyperlinks(relocated.cells, "s", "row", splice, budget());
  expect(readStoredCell(result.cells, 4, 0)).toMatchObject({value: {hyperlink: {range: range(4, 6)}}});
  expect(readStoredCell(result.cells, 2, 0).present).toBe(false);
  const columns = prepareStructuralHyperlinks(result.cells, "s", "col", new AxisSplice("insert", 10, 1, 3), budget());
  expect(readStoredCell(columns.cells, 4, 0)).toMatchObject({value: {hyperlink: {range: {start: {col: 0}, end: {col: 5}}}}});
});

it("preserves no-op identity and discards budget failures on sparse hosts", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  for (const row of [0, 500_000]) editor.set(row, 16383, {content: literal, hyperlink: {kind: "range", sheetId: "s", range: range(1, 2)}});
  const cells = editor.finish().cells, splice = new AxisSplice("insert", 10, 0, 1);
  const unchanged = prepareStructuralHyperlinks(cells, "other", "row", splice, budget());
  expect(unchanged.cells).toBe(cells); expect(unchanged.changes).toEqual([]);
  for (const limits of [{maxCellReads: 1}, {maxMaterializedCells: 1}])
    expect(() => prepareStructuralHyperlinks(cells, "s", "row", splice, budget(limits))).toThrow("Calculation limit");
  expect(readStoredCell(cells, 0, 16383)).toMatchObject({value: {hyperlink: {range: range(1, 2)}}});
});

it("preserves beyond-grid reversed link targets and invalidates only true hard-limit overflow", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(0, 0, {content: literal, hyperlink: {kind: "range", sheetId: "s", range: range(100, 50)}});
  const cells = editor.finish().cells;
  const result = prepareStructuralHyperlinks(cells, "s", "row", new AxisSplice("insert", 10, 5, 2), budget());
  const removed = readStoredCell<AuthoredCell>(result.cells, 0, 0);
  expect(removed).toMatchObject({value: {content: literal}});
  expect(removed).toMatchObject({value: {hyperlink: {range: range(102, 52)}}});
  const hard = new CellEditor<AuthoredCell>(null);
  hard.set(0, 0, {content: literal, hyperlink: {kind: "range", sheetId: "s", range: range(1048575, 1048575)}});
  const overflow = prepareStructuralHyperlinks(hard.finish().cells, "s", "row", new AxisSplice("insert", 10, 5, 2), budget());
  const lost = readStoredCell<AuthoredCell>(overflow.cells, 0, 0);
  expect(lost.present && lost.value.hyperlink).toBeUndefined();
  const surviving = prepareStructuralHyperlinks(cells, "s", "row", new AxisSplice("insert", 110, 5, 2), budget());
  expect(readStoredCell(surviving.cells, 0, 0)).toMatchObject({value: {hyperlink: {range: range(102, 52)}}});
});

it("splits exact generated and authored targets while preserving hyperlink metadata", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(0, 0, {content: literal, hyperlink: {kind: "range", sheetId: "s", range: range(1, 5), display: "Go", tooltip: "Tip"}});
  const cells = editor.finish().cells;
  const regions = [{id: "p", range: range(0, 2), destination: {row: 0, col: 0}}];
  const moved = prepareStructuralHyperlinks(cells, "s", "row", new AxisSplice("insert", 10, 1, 2), budget(), regions);
  expect(readStoredCell(moved.cells, 0, 0)).toMatchObject({value: {hyperlink: {kind: "range", sheetId: "s",
    areas: [range(1, 2), range(5, 7)], display: "Go", tooltip: "Tip"}}});
  const removed = prepareStructuralHyperlinks(moved.cells, "s", "row", new AxisSplice("delete", 12, 0, 8), budget());
  const cell = readStoredCell<AuthoredCell>(removed.cells, 0, 0);
  expect(cell).toMatchObject({value: {content: literal}});
  expect(cell.present && cell.value.hyperlink).toBeUndefined();
});
