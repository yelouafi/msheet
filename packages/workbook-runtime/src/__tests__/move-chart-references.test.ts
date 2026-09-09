import {expect, it} from "vitest";
import type {ChartSheetObject} from "../model/chart";
import {ownData} from "../internal/owned-data";
import {moveChartReferences} from "../features/move-chart-references";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const ref = (first = 1, last = 4, sheetId = "source", col = 1) => ({sheetId, range: {start: {row: first, col}, end: {row: last, col}}});
const cell = {sheetId: "source", cell: {row: 1, col: 1}};
const move = {sourceSheetId: "source", targetSheetId: "target", targetSheetName: "Target",
  bounds: {topLeft: {row: 1, col: 1}, bottomRight: {row: 4, col: 1}}, start: {row: 8, col: 3}};
const object = () => ownData<ChartSheetObject>({id: "c", name: "Chart", kind: "chart", sheetId: "host", zIndex: 5,
  anchor: {cell: {row: 0, col: 0}, offsetX: 0, offsetY: 0, width: 100, height: 100}, chart: {
    source: {...ref(), kind: "range", orientation: "columns"}, categorySource: ref(4, 1),
    series: [{name: "Keep", valuesSource: ref(), xValuesSource: ref(), bubbleSizeSource: ref(), nameSource: cell}],
    title: "Fallback", titleOptions: {source: cell, position: "above"},
    axes: Object.fromEntries(["primaryCategory", "primaryValue", "secondaryCategory", "secondaryValue"].map(key => [key, {title: {text: "Axis", source: cell}}])),
  }});

it("moves every direct data/text source while preserving chart placement and metadata", () => {
  const current = ownData({c: object()}), next = moveChartReferences(current, move, budget());
  const chart = next.c.kind === "chart" ? next.c.chart! : undefined;
  expect(chart?.source).toEqual({...ref(8, 11, "target", 3), kind: "range", orientation: "columns"});
  expect(chart?.categorySource).toEqual(ref(11, 8, "target", 3));
  const expectedCell = {sheetId: "target", cell: {row: 8, col: 3}};
  expect(chart?.series?.[0]).toMatchObject({name: "Keep", valuesSource: ref(8, 11, "target", 3),
    xValuesSource: ref(8, 11, "target", 3), bubbleSizeSource: ref(8, 11, "target", 3), nameSource: expectedCell});
  expect(chart?.titleOptions).toEqual({position: "above", source: expectedCell});
  for (const axis of Object.values(chart?.axes ?? {})) expect(axis.title).toEqual({text: "Axis", source: expectedCell});
  expect(next.c.anchor).toBe(current.c.anchor); expect(next.c.sheetId).toBe("host"); expect(next.c.zIndex).toBe(5);
  expect(current.c.chart?.source).toEqual({...ref(), kind: "range", orientation: "columns"});
});

it("preserves area order and gaps and rejects cross-sheet area divergence", () => {
  const original = object();
  const current = ownData({c: {...original, chart: {categorySource: {sheetId: "source", areas: [ref(4, 3).range, ref(1, 1).range]}}}});
  const next = moveChartReferences(current, move, budget());
  expect(next.c).toMatchObject({chart: {categorySource: {sheetId: "target", areas: [ref(11, 10, "target", 3).range, ref(8, 8, "target", 3).range]}}});
  const divergent = ownData({c: {...original, chart: {categorySource: {sheetId: "source", areas: [ref(1, 1).range, ref(9, 9).range]}}}});
  expect(() => moveChartReferences(divergent, move, budget())).toThrow(/different worksheets/);
  const same = moveChartReferences(divergent, {...move, targetSheetId: "source", targetSheetName: "Source"}, budget());
  expect(same.c).toMatchObject({chart: {categorySource: {areas: [ref(8, 8, "source", 3).range, ref(9, 9).range]}}});
});

it("rejects partial references and exhausted work without changing earlier owners", () => {
  const original = object(), current = ownData({first: original,
    later: {...original, id: "later", chart: {categorySource: ref(0, 2)}}});
  expect(() => moveChartReferences(current, move, budget())).toThrow(/partially/);
  expect(current.first).toBe(original);
  expect(() => moveChartReferences({c: original}, move, budget({maxDependencyEdges: 1}))).toThrow(/maxDependencyEdges/);
});

it("retains unrelated and identity-owned sources and handles sparse distant references", () => {
  const original = object(), current = ownData({c: {...original, chart: {source: {kind: "namedRange" as const, name: "Values", orientation: "columns" as const},
    categorySource: ref(999_999, 999_999, "elsewhere")}}});
  expect(moveChartReferences(current, move, budget())).toBe(current);
  const sparse = ownData({c: {...original, chart: {categorySource: ref(999_999, 999_999)}}});
  const next = moveChartReferences(sparse, {...move, bounds: {topLeft: {row: 0, col: 1}, bottomRight: {row: 999_999, col: 1}}, start: {row: 0, col: 3}},
    budget({maxCellReads: 2, maxMaterializedCells: 5, maxDependencyEdges: 2}));
  expect(next.c).toMatchObject({chart: {categorySource: ref(999_999, 999_999, "target", 3)}});
});
