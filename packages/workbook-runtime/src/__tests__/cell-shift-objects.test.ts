import { expect, it } from "vitest";
import type { SheetObject } from "../model/chart";
import { ownData } from "../internal/owned-data";
import { CellShift } from "../internal/cell-shift";
import { prepareCellShiftObjectAnchors } from "../features/cell-shift-object-anchors";
import { prepareCellShiftChartReferences } from "../features/cell-shift-chart-references";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const area = (row: number, col = 1) => ({start: {row, col}, end: {row, col}});
const cell = {sheetId: "data", cell: {row: 2, col: 1}};
const ref = {sheetId: "data", range: {start: {row: 2, col: 1}, end: {row: 4, col: 1}}};
const chart = ownData<Extract<SheetObject, {kind: "chart"}>>({id: "chart", name: "Chart", kind: "chart", sheetId: "data", zIndex: 3,
  anchor: {cell: {row: 2, col: 1}, offsetX: 3, offsetY: 7, width: 100, height: 100},
  chart: {source: {...ref, kind: "range", orientation: "columns"}, categorySource: ref,
    series: [{name: "Keep", valuesSource: ref, xValuesSource: ref, bubbleSizeSource: ref, nameSource: cell}],
    title: "Fallback", titleOptions: {source: cell, position: "above"}, axes: {primaryValue: {title: {text: "Axis", source: cell}}}}});

it("moves only lane-owned anchors, retains slicers at deleted boundaries and rejects insertion loss", () => {
  const slicer: SheetObject = {id: "slicer", name: "Slicer", kind: "slicer", sheetId: "data", zIndex: 0, anchor: chart.anchor,
    slicer: {sourceId: "source", fieldId: "f", pivotTableIds: [], selectedMemberKeys: []}};
  const outside = {...chart, id: "outside", anchor: {...chart.anchor, cell: {row: 2, col: 0}}}, foreign = {...chart, id: "foreign", sheetId: "report"};
  const input = ownData({chart, slicer, outside, foreign});
  const moved = prepareCellShiftObjectAnchors(input, "data", new CellShift("insert", "row", 10, 0, 1, 1, 1), budget());
  expect(moved.objects.chart.anchor).toEqual({...chart.anchor, cell: {row: 3, col: 1}});
  expect(moved.objects.outside).toBe(input.outside); expect(moved.objects.foreign).toBe(input.foreign);
  const removed = prepareCellShiftObjectAnchors(input, "data", new CellShift("delete", "row", 10, 2, 1, 1, 1), budget());
  expect(removed.removedObjectIds).toEqual(["chart"]); expect(removed.objects.slicer).toEqual(input.slicer);
  expect(() => prepareCellShiftObjectAnchors(input, "data", new CellShift("insert", "row", 10, 0, 10, 1, 1), budget())).toThrow("discard");
  expect(input.chart).toBe(chart);
});

it("projects every chart reference family and detaches deleted references while retaining presentation", () => {
  const input = ownData({chart});
  const next = prepareCellShiftChartReferences(input, "data", new CellShift("insert", "row", 10, 0, 1, 1, 1), budget()).chart;
  expect(next).toMatchObject({chart: {source: {range: {start: {row: 3}, end: {row: 5}}}, categorySource: {range: {start: {row: 3}}},
    series: [{valuesSource: {range: {start: {row: 3}}}, xValuesSource: {range: {start: {row: 3}}}, bubbleSizeSource: {range: {start: {row: 3}}}, nameSource: {cell: {row: 3}}}],
    titleOptions: {source: {cell: {row: 3}}}, axes: {primaryValue: {title: {source: {cell: {row: 3}}}}}}});
  expect(next.anchor).toBe(chart.anchor);
  const deleted = prepareCellShiftChartReferences(input, "data", new CellShift("delete", "row", 10, 2, 3, 1, 1), budget()).chart;
  expect(deleted.kind).toBe("chart");
  if (deleted.kind !== "chart" || !deleted.chart) throw new Error("Missing chart");
  expect(deleted.chart.source).toBeUndefined(); expect(deleted.chart.categorySource).toBeUndefined(); expect(deleted.chart.series).toEqual([]);
  expect(deleted.chart.titleOptions).toEqual({position: "above"}); expect(deleted.chart.axes?.primaryValue?.title).toEqual({text: "Axis"});
  expect(deleted.chart.title).toBe("Fallback");
});

it("preserves area and lane ownership, reversed ranges and bounded failure", () => {
  const input = ownData({chart: {...chart, chart: {...chart.chart, categorySource: {sheetId: "data", areas: [area(2), area(6), area(2, 0)]},
    source: {...ref, kind: "range" as const, orientation: "columns" as const, range: {start: {row: 6, col: 1}, end: {row: 2, col: 1}}}}}});
  const next = prepareCellShiftChartReferences(input, "data", new CellShift("delete", "row", 10, 2, 1, 1, 1), budget()).chart;
  expect(next).toMatchObject({chart: {categorySource: {areas: [area(2, 0), area(5)]}, source: {range: {start: {row: 5, col: 1}, end: {row: 2, col: 1}}}}});
  expect(prepareCellShiftChartReferences(input, "foreign", new CellShift("insert", "row", 10, 0, 1, 1, 1), budget())).toBe(input);
  expect(() => prepareCellShiftChartReferences(input, "data", new CellShift("insert", "row", 10, 0, 1, 1, 1),
    budget({maxCellReads: 1}))).toThrow("Calculation limit");
});
