import { expect, it } from "vitest";
import type { ChartSheetObject } from "@msheet/core/types";
import { ownData } from "../internal/owned-data";
import { AxisSplice } from "../internal/axis-splice";
import { prepareStructuralChartReferences } from "../features/structural-chart-references";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const ref = (first = 1, last = 4) => ({sheetId: "source", range: {start: {row: first, col: 1}, end: {row: last, col: 1}}});
const cell = {sheetId: "source", cell: {row: 1, col: 1}};
const object = () => ownData<ChartSheetObject>({id: "c", name: "Chart", kind: "chart", sheetId: "host", zIndex: 0,
  anchor: {cell: {row: 0, col: 0}, offsetX: 0, offsetY: 0, width: 100, height: 100}, chart: {
    source: {...ref(), kind: "range", orientation: "columns"}, categorySource: ref(),
    series: [{name: "Keep", valuesSource: ref(), xValuesSource: ref(), bubbleSizeSource: ref(), nameSource: cell}],
    title: "Fallback", titleOptions: {source: cell, position: "above"},
    axes: Object.fromEntries(["primaryCategory", "primaryValue", "secondaryCategory", "secondaryValue"].map(key => [key, {title: {text: "Axis", source: cell}}])),
  }});

it("projects every explicit source family across sheets while retaining chart anchors and presentation", () => {
  const current = ownData({c: object()});
  const result = prepareStructuralChartReferences(current, "source", "row", new AxisSplice("insert", 10, 1, 2), budget());
  const chart = result.c.kind === "chart" ? result.c.chart : undefined;
  expect(chart?.source).toMatchObject({...ref(3, 6), orientation: "columns"});
  expect(chart?.categorySource).toEqual(ref(3, 6));
  expect(chart?.series?.[0]).toMatchObject({name: "Keep", valuesSource: ref(3, 6), xValuesSource: ref(3, 6), bubbleSizeSource: ref(3, 6), nameSource: {cell: {row: 3}}});
  expect(chart?.titleOptions).toMatchObject({source: {cell: {row: 3}}, position: "above"});
  for (const axis of Object.values(chart?.axes ?? {})) expect(axis.title).toMatchObject({text: "Axis", source: {cell: {row: 3}}});
  expect(result.c.anchor).toBe(current.c.anchor);
  expect(prepareStructuralChartReferences(result, "source", "row", new AxisSplice("delete", 12, 1, 2), budget())).toEqual(current);
});

it("detaches wholly deleted sources without deleting charts or their fallback titles", () => {
  const current = ownData({c: object()});
  const result = prepareStructuralChartReferences(current, "source", "row", new AxisSplice("delete", 10, 1, 4), budget());
  const chart = result.c.kind === "chart" ? result.c.chart : undefined;
  expect(chart?.source).toBeUndefined(); expect(chart?.categorySource).toBeUndefined();
  expect(chart?.series).toEqual([]);
  expect(chart?.title).toBe("Fallback"); expect(chart?.titleOptions).toEqual({position: "above"});
  for (const axis of Object.values(chart?.axes ?? {})) expect(axis.title).toEqual({text: "Axis"});
  expect(current.c.chart?.series).toHaveLength(1);
});

it("preserves unrelated references and rejects exhausted projection budgets", () => {
  const current = ownData({c: object()}), splice = new AxisSplice("insert", 10, 0, 1);
  expect(prepareStructuralChartReferences(current, "other", "col", splice, budget())).toBe(current);
  const result = prepareStructuralChartReferences(current, "source", "col", splice, budget());
  expect(result.c).toMatchObject({chart: {categorySource: {range: {start: {col: 2}, end: {col: 2}}}}});
  expect(() => prepareStructuralChartReferences(current, "source", "row", splice, budget({maxCellReads: 1}))).toThrow("Calculation limit");
  expect(current.c.chart?.categorySource).toEqual(ref());
});

it("keeps generated single-cell sources while ordinary cells in the deleted band detach", () => {
  const original = object();
  const current = ownData({c: {...original, chart: {...original.chart,
    titleOptions: {source: {sheetId: "source", cell: {row: 1, col: 5}}},
  }}});
  const regions = [{id: "pivot", range: {start: {row: 0, col: 0}, end: {row: 4, col: 2}}, destination: {row: 0, col: 0}}];
  const result = prepareStructuralChartReferences(current, "source", "row", new AxisSplice("delete", 10, 1, 1), budget(), regions);
  const chart = result.c.kind === "chart" ? result.c.chart : undefined;
  expect(chart?.series?.[0].nameSource).toEqual(cell);
  for (const axis of Object.values(chart?.axes ?? {})) expect(axis.title?.source).toEqual(cell);
  expect(chart?.titleOptions?.source).toBeUndefined();
  expect(current.c.chart.titleOptions.source).toEqual({sheetId: "source", cell: {row: 1, col: 5}});
});

it("moves generated cell sources on either axis without mutating the retained source", () => {
  for (const axis of ["row", "col"] as const) {
    const current = ownData({c: object()});
    const destination = {row: 0, col: 0, [axis]: 2};
    const regions = [{id: "pivot", range: {start: {row: 0, col: 0}, end: {row: 4, col: 2}}, destination}];
    const result = prepareStructuralChartReferences(current, "source", axis, new AxisSplice("insert", 10, 0, 2), budget(), regions);
    const chart = result.c.kind === "chart" ? result.c.chart : undefined;
    expect(chart?.titleOptions?.source).toEqual({sheetId: "source", cell: {row: 1, col: 1, [axis]: 3}});
    expect(current.c.chart?.titleOptions?.source).toEqual(cell);
  }
});

it("preserves exact split membership in every rectangular chart source family", () => {
  const current = ownData({c: object()});
  const regions = [{id: "p", range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, destination: {row: 0, col: 0}}];
  const result = prepareStructuralChartReferences(current, "source", "row", new AxisSplice("insert", 10, 1, 2), budget(), regions);
  const expected = {sheetId: "source", areas: [ref(1, 2).range, ref(5, 6).range]};
  const chart = result.c.kind === "chart" ? result.c.chart : undefined;
  expect(chart?.source).toEqual({...expected, kind: "range", orientation: "columns"});
  expect(chart?.categorySource).toEqual(expected);
  for (const key of ["valuesSource", "xValuesSource", "bubbleSizeSource"] as const) expect(chart?.series?.[0][key]).toEqual(expected);
  const restored = prepareStructuralChartReferences(result, "source", "row", new AxisSplice("delete", 12, 1, 2), budget(), regions);
  expect(restored).toEqual(current);
});
