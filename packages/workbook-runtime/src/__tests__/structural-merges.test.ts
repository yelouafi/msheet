import { expect, it } from "vitest";
import { cellKey } from "@msheet/core/cell-address";
import { ownData } from "../internal/owned-data";
import { CellEditor, readStoredCell } from "../internal/cell-store";
import type { AuthoredCell } from "../model/workbook";
import { AxisSplice } from "../internal/axis-splice";
import { prepareStructuralMerges } from "../features/structural-merges";
import { prepareStructuralCellPositions } from "../features/structural-cell-positions";
import { decodeDocumentMerges } from "../features/document-sheet-geometry";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));

it("moves canonical anchors and expands interior insertions without changing source geometry", () => {
  const current = ownData({[cellKey(1, 1)]: {start: {row: 1, col: 1}, end: {row: 3, col: 3}}});
  const result = prepareStructuralMerges(current, "row", new AxisSplice("insert", 10, 1, 2), budget());
  expect(result).toEqual({[cellKey(3, 1)]: {start: {row: 3, col: 1}, end: {row: 5, col: 3}}});
  expect(decodeDocumentMerges(result, {rows: 10, cols: 10}, budget())).toEqual(result);
  const expanded = prepareStructuralMerges(result, "col", new AxisSplice("insert", 10, 2, 2), budget());
  expect(expanded[cellKey(3, 1)].end.col).toBe(5);
  expect(prepareStructuralMerges(result, "row", new AxisSplice("delete", 10, 1, 2), budget())).toEqual(current);
  expect(current[cellKey(1, 1)].start.row).toBe(1);
});

it("drops deleted and single-cell merges and does not resurrect deleted anchor content", () => {
  const current = ownData({[cellKey(1, 0)]: {start: {row: 1, col: 0}, end: {row: 3, col: 1}},
    [cellKey(1, 3)]: {start: {row: 1, col: 3}, end: {row: 2, col: 3}}});
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(1, 0, {content: {kind: "literal", input: "Deleted", value: "Deleted"}, note: {author: "A", text: "Anchor"}});
  const original = editor.finish().cells, splice = new AxisSplice("delete", 10, 1, 1);
  const result = prepareStructuralMerges(current, "row", splice, budget());
  expect(result).toEqual({[cellKey(1, 0)]: {start: {row: 1, col: 0}, end: {row: 2, col: 1}}});
  const moved = prepareStructuralCellPositions(original, "row", splice, budget());
  expect(readStoredCell(moved.cells, 1, 0).present).toBe(false);
  expect(readStoredCell(original, 1, 0).present).toBe(true);
  expect(prepareStructuralMerges(current, "row", new AxisSplice("delete", 10, 1, 3), budget())).toEqual({});
});

it("retains no-op identity and bounds sparse merge catalogs", () => {
  const current = ownData({[cellKey(0, 0)]: {start: {row: 0, col: 0}, end: {row: 100_000_000, col: 1}}});
  const splice = new AxisSplice("insert", 100_000_002, 1, 1);
  expect(prepareStructuralMerges(current, "row", splice, budget({maxCellReads: 1, maxMaterializedCells: 1}))[cellKey(0, 0)].end.row).toBe(100_000_001);
  expect(prepareStructuralMerges(current, "row", new AxisSplice("insert", 100_000_002, 100_000_001, 1), budget())).toBe(current);
  const two = {...current, [cellKey(0, 3)]: {start: {row: 0, col: 3}, end: {row: 2, col: 3}}};
  expect(() => prepareStructuralMerges(two, "row", splice, budget({maxCellReads: 1}))).toThrow("Calculation limit");
  expect(current[cellKey(0, 0)].end.row).toBe(100_000_000);
});
