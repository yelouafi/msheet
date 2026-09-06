import { expect, it } from "vitest";
import { copySheetExternalSlicerConnections } from "../features/sheet-copy-external-slicers";
import { ownData } from "../internal/owned-data";
import type { SheetObject } from "../model/chart";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const object = ownData<Extract<SheetObject, {kind: "slicer"}>>({id: "control", sheetId: "external", name: "Control", kind: "slicer", zIndex: 0,
  anchor: {cell: {row: 0, col: 0}, offsetX: 0, offsetY: 0, width: 100, height: 100},
  slicer: {sourceId: "source", fieldId: "amount", pivotTableIds: ["first", "second"]}});
const objects = {control: object}, mapping = {objects: {}, pivots: {first: "copy-first", second: "copy-second"}};
const reports = {"copy-first": {sourceId: "source"}, "copy-second": {sourceId: "new-source"}};

it("extends only external controls whose copied reports share the source", () => {
  expect(copySheetExternalSlicerConnections(objects, mapping, reports, budget())).toEqual({control: {...object,
    slicer: {...object.slicer, pivotTableIds: ["first", "second", "copy-first"]}}});
  expect(copySheetExternalSlicerConnections(objects, {...mapping, objects: {control: "copy-control"}}, reports, budget())).toEqual({});
  expect(copySheetExternalSlicerConnections(objects, {...mapping, pivots: {}}, reports, budget())).toEqual({});
  expect(object.slicer.pivotTableIds).toEqual(["first", "second"]);
});

it("rejects missing reports and exhausted traversal/allocation budgets without mutation", () => {
  expect(() => copySheetExternalSlicerConnections(objects, mapping, {}, budget())).toThrow("Missing copied");
  for (const limits of [{maxDependencyEdges: 1}, {maxMaterializedCells: 1}]) {
    expect(() => copySheetExternalSlicerConnections(objects, mapping, reports,
      createCalculationBudget(resolveCalculationLimits(limits)))).toThrow();
  }
  expect(object.slicer.pivotTableIds).toEqual(["first", "second"]);
});
