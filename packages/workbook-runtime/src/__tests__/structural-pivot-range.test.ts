import { expect, it } from "vitest";
import { createPivotRangeSource } from "@msheet/pivot";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import { prepareStructuralPivotRange } from "../features/structural-pivot-range";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const source = ownData({...createPivotRangeSource({id: "s", sheetId: "sheet", range: {start: {row: 2, col: 2}, end: {row: 10, col: 4}}, fieldIds: ["a", "b", "c"]}), refreshPolicy: "manual" as const});
it("projects deleted columns by identity and inserts only caller-reserved identities", () => {
  const deleted = prepareStructuralPivotRange(source, "col", new AxisSplice("delete", 30, 3, 1), [], budget());
  expect(deleted.source!.fieldIds).toEqual(["a", "c"]); expect(deleted.removedFieldIds).toEqual(["b"]);
  const inserted = prepareStructuralPivotRange(source, "col", new AxisSplice("insert", 30, 3, 2), ["new1", "new2"], budget());
  expect(inserted.source!.fieldIds).toEqual(["a", "new1", "new2", "b", "c"]);
  expect(inserted.source!.range.end.col).toBe(6);
  expect(() => prepareStructuralPivotRange(source, "col", new AxisSplice("insert", 30, 3, 1), ["b"], budget())).toThrow("distinct");
});
it("keeps empty data behind the original header and rejects accidental header promotion", () => {
  const empty = prepareStructuralPivotRange(source, "row", new AxisSplice("delete", 30, 3, 8), [], budget());
  expect(empty.source!.range).toEqual({start: {row: 2, col: 2}, end: {row: 2, col: 4}});
  expect(() => prepareStructuralPivotRange(source, "row", new AxisSplice("delete", 30, 2, 1), [], budget())).toThrow("schema conversion");
  expect(prepareStructuralPivotRange(source, "row", new AxisSplice("delete", 30, 2, 9), [], budget()).source).toBeNull();
});
it("moves boundary insertions without inventing fields or mutating input", () => {
  const moved = prepareStructuralPivotRange(source, "col", new AxisSplice("insert", 30, 2, 3), [], budget());
  expect(moved.source!.fieldIds).toEqual(source.fieldIds); expect(moved.source!.range.start.col).toBe(5);
  expect(source.range.start.col).toBe(2);
  expect(() => prepareStructuralPivotRange(source, "col", new AxisSplice("insert", 30, 3, 1), [], budget())).toThrow("reserved");
});

it("removes overflowing source fields without adding fields outside the surviving range", () => {
  const result = prepareStructuralPivotRange(source, "col", new AxisSplice("insert", 5, 3, 4), [], budget());
  expect(result.source!.range).toEqual({start: {row: 2, col: 2}, end: {row: 10, col: 2}});
  expect(result.source!.fieldIds).toEqual(["a"]);
  expect(result.removedFieldIds).toEqual(["b", "c"]);
});
