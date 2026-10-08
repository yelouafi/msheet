import { expect, it } from "vitest";
import type { SheetObject } from "@msheet/core/types";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import { prepareStructuralObjectAnchors } from "../features/structural-object-anchors";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const header = {name: "Object", sheetId: "s", zIndex: 2, anchor: {cell: {row: 3, col: 3}, offsetX: 7, offsetY: 9, width: 100, height: 80}};
const objects = () => ownData<Record<string, SheetObject>>({
  image: {...header, id: "image", kind: "image", image: {contentType: "image/png", data: "AQ=="}},
  chart: {...header, id: "chart", kind: "chart", chart: {title: "Chart"}},
  slicer: {...header, id: "slicer", kind: "slicer", slicer: {sourceId: "source", fieldId: "field", pivotTableIds: ["pivot"], selectedMemberKeys: []}},
  other: {...header, id: "other", kind: "chart", sheetId: "other"},
});

it("moves all anchored object kinds while preserving payloads, offsets and retained catalogs", () => {
  const current = objects();
  for (const axis of ["row", "col"] as const) {
    const result = prepareStructuralObjectAnchors(current, "s", axis, new AxisSplice("insert", 10, 2, 2), budget());
    expect(result.removedObjectIds).toEqual([]);
    for (const id of ["image", "chart", "slicer"]) {
      expect(result.objects[id].anchor.cell[axis]).toBe(5);
      expect(result.objects[id].anchor).toMatchObject({offsetX: 7, offsetY: 9, width: 100, height: 80});
    }
    expect(result.objects.slicer).toMatchObject({slicer: {selectedMemberKeys: [], pivotTableIds: ["pivot"]}});
    expect(result.objects.other).toBe(current.other);
    expect(prepareStructuralObjectAnchors(result.objects, "s", axis, new AxisSplice("delete", 10, 2, 2), budget()).objects).toEqual(current);
    expect(current.image.anchor.cell[axis]).toBe(3);
  }
});

it("reports deleted visual objects while retaining slicer control identity at a surviving anchor", () => {
  const current = objects();
  const result = prepareStructuralObjectAnchors(current, "s", "row", new AxisSplice("delete", 10, 2, 3), budget());
  expect(result.removedObjectIds).toEqual(["image", "chart"]);
  expect(Object.keys(result.objects)).toEqual(["slicer", "other"]);
  expect(result.objects.slicer.anchor.cell.row).toBe(2);
  const terminal = prepareStructuralObjectAnchors(current, "s", "col", new AxisSplice("delete", 10, 2, 8), budget());
  expect(terminal.objects.slicer.anchor.cell.col).toBe(2);
  expect(current.slicer.anchor.cell.col).toBe(3);
});

it("keeps no-op identity and bounds catalog projection", () => {
  const current = objects(), splice = new AxisSplice("insert", 10, 2, 2);
  expect(prepareStructuralObjectAnchors(current, "missing", "row", splice, budget()).objects).toBe(current);
  for (const limits of [{maxCellReads: 1}, {maxMaterializedCells: 1}])
    expect(() => prepareStructuralObjectAnchors(current, "s", "row", splice, budget(limits))).toThrow("Calculation limit");
  expect(Object.keys(current)).toHaveLength(4);
});
