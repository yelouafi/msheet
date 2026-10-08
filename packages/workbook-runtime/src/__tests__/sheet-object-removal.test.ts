import { expect, it } from "vitest";
import type { ChartSheetObject, SheetObject } from "@msheet/core/types";
import { ownData } from "../internal/owned-data";
import { prepareSheetObjectRemoval } from "../features/sheet-object-removal";
const cell = {row: 0, col: 0};
const anchor = {cell, offsetX: 0, offsetY: 0, width: 100, height: 100};
const range = {start: cell, end: {row: 2, col: 0}};
const deadRange = {sheetId: "deleted", range};
const deadCell = {sheetId: "deleted", cell};
function chart(id: string, spec: ChartSheetObject["chart"]): ChartSheetObject {
  return {id, kind: "chart", name: id, sheetId: "kept", anchor, zIndex: 0, chart: spec};
}

it("cleans every chart reference role while retaining literal labels and owned inputs", () => {
  const object = ownData(chart("chart", {source: {kind: "range", ...deadRange, orientation: "columns"}, title: "Kept title",
    titleOptions: {source: deadCell, position: "above"}, categorySource: deadRange,
    axes: {primaryCategory: {title: {source: deadCell, text: "Kept axis"}}},
    series: [{name: "Removed values", valuesSource: deadRange}, {name: "Kept series", valuesSource: {sheetId: "kept", range},
      nameSource: deadCell, xValuesSource: deadRange, bubbleSizeSource: deadRange}],
  }));
  const result = prepareSheetObjectRemoval({sheetId: "deleted", objects: {chart: object}, removedTables: [], removedPivots: []});
  const actual = result.objects.chart.chart!;
  expect(actual.source).toBeUndefined();
  expect(actual.categorySource).toBeUndefined();
  expect(actual.titleOptions?.source).toBeUndefined();
  expect(actual.title).toBe("Kept title");
  expect(actual.axes?.primaryCategory?.title).toEqual({text: "Kept axis"});
  expect(actual.series).toEqual([{name: "Kept series", valuesSource: {sheetId: "kept", range}}]);
  expect(object.chart?.source).toBeDefined();
  expect(object.chart?.series).toHaveLength(2);
});

it("cleans direct sources while deferring named sources to final reconciliation", () => {
  const objects = ownData<Record<string, SheetObject>>({
    table: chart("table", {source: {kind: "table", tableId: "deleted-table", orientation: "columns"}}),
    named: chart("named", {source: {kind: "namedRange", name: "Range", orientation: "columns"}}),
    pivot: chart("pivot", {source: {kind: "pivotTableResult", pivotTableId: "deleted-pivot", orientation: "columns"}}),
    pivotChart: chart("pivotChart", {pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: "deleted-pivot", orientation: "columns"}}),
  });
  const result = prepareSheetObjectRemoval({sheetId: "deleted", objects, removedTables: ["deleted-table"], removedPivots: ["deleted-pivot"]});
  expect(result.objects.table.chart?.source).toBeUndefined();
  expect(result.objects.pivot).toBe(objects.pivot);
  expect(result.objects.named).toBe(objects.named);
  expect(result.objects.pivotChart).toBeUndefined();
  expect(result.removedObjectIds).toEqual(["pivotChart"]);
});

it("removes owned objects and orphan slicers, trims timelines, and preserves unrelated identities", () => {
  const slicer = (id: string, sheetId: string, pivotTableIds: string[], presentation: "list" | "timeline"): SheetObject => ({
    id, kind: "slicer", name: id, sheetId, anchor, zIndex: 0, slicer: {sourceId: "source", fieldId: "field", pivotTableIds, presentation},
  });
  const objects = ownData<Record<string, SheetObject>>(Object.fromEntries([
    ["owned", slicer("owned", "deleted", ["kept-pivot"], "list")],
    ["orphan", slicer("orphan", "kept", ["deleted-pivot"], "list")],
    ["timeline", slicer("timeline", "kept", ["deleted-pivot", "kept-pivot"], "timeline")],
    ["__proto__", chart("__proto__", {title: "Keep me"})],
  ]));
  const result = prepareSheetObjectRemoval({sheetId: "deleted", objects, removedTables: [], removedPivots: ["deleted-pivot"]});
  expect(result.removedObjectIds).toEqual(["owned", "orphan"]);
  expect(result.objects.timeline).toMatchObject({slicer: {presentation: "timeline", pivotTableIds: ["kept-pivot"]}});
  expect(result.objects.__proto__).toBe(objects.__proto__);
});

it("removes Pivot dependents without treating absent chart references as a deleted sheet", () => {
  const objects = ownData<Record<string, SheetObject>>({
    pivotChart: chart("pivotChart", {pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: "removed", orientation: "columns"}}),
    ordinary: chart("ordinary", {source: {kind: "pivotTableResult", pivotTableId: "removed", orientation: "columns"}, title: "Keep", titleOptions: {position: "above"}}),
    untouched: chart("untouched", {series: [{name: "Literal"}], title: "Keep", titleOptions: {position: "above"}, axes: {primaryCategory: {title: {text: "Axis"}}}}),
    slicer: {id: "slicer", kind: "slicer", name: "Slicer", sheetId: "kept", anchor, zIndex: 0,
      slicer: {sourceId: "source", fieldId: "field", pivotTableIds: ["removed", "kept"], presentation: "list"}},
  });
  const prepared = prepareSheetObjectRemoval({objects, removedTables: [], removedPivots: ["removed"]});
  expect(prepared.objects.pivotChart).toBeUndefined();
  expect(prepared.objects.ordinary).toBe(objects.ordinary);
  expect(prepared.objects.untouched).toBe(objects.untouched);
  expect(prepared.objects.slicer).toMatchObject({slicer: {pivotTableIds: ["kept"]}});
});
