import { expect, it } from "vitest";
import { createPivotRegionSource } from "@msheet/pivot";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import { prepareStructuralPivotRegion } from "../features/structural-pivot-region";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const source = ownData(createPivotRegionSource({id: "s", sheetId: "sheet", headerRow: 2,
  dataRange: {start: {row: 3, col: 2}, end: {row: 10, col: 4}},
  fields: [{id: "a", name: "A", sourceColumn: 2}, {id: "b", name: "B", sourceColumn: 4}]}, {rows: 30, cols: 30}));
it("moves explicit fields through insertion without widening the schema", () => {
  const result = prepareStructuralPivotRegion(source, "col", new AxisSplice("insert", 30, 3, 2), budget());
  expect(result.source!.fields).toEqual([{id: "a", name: "A", sourceColumn: 2}, {id: "b", name: "B", sourceColumn: 6}]);
  expect(result.source!.dataRange!.end.col).toBe(6);
  expect(result.source!.revision).toBe(source.revision);
  expect(result.removedFieldIds).toEqual([]);
});
it("returns removed field identities and retires a source only when its schema disappears", () => {
  const partial = prepareStructuralPivotRegion(source, "col", new AxisSplice("delete", 30, 2, 1), budget());
  expect(partial.removedFieldIds).toEqual(["a"]);
  expect(partial.source!.fields).toEqual([{id: "b", name: "B", sourceColumn: 3}]);
  const entire = prepareStructuralPivotRegion(source, "col", new AxisSplice("delete", 30, 2, 3), budget());
  expect(entire.source).toBeNull(); expect(entire.removedFieldIds).toEqual(["a", "b"]);
});
it("keeps empty data sources and removes deleted header ownership without promotion", () => {
  const empty = prepareStructuralPivotRegion(source, "row", new AxisSplice("delete", 30, 3, 8), budget()).source!;
  expect(empty.dataRange).toBeNull(); expect(empty.headerRow).toBe(2); expect(empty.fields).toEqual(source.fields);
  const headerless = prepareStructuralPivotRegion(source, "row", new AxisSplice("delete", 30, 2, 1), budget()).source!;
  expect(headerless.headerRow).toBeNull(); expect(headerless.dataRange!.start.row).toBe(2);
  expect(() => prepareStructuralPivotRegion(source, "col", new AxisSplice("insert", 30, 3, 2),
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 1})))).toThrow("limit");
  expect(source.fields[1].sourceColumn).toBe(4);
});
