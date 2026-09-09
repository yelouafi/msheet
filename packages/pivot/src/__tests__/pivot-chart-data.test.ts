import {expect, it} from "vitest";
import {numberBackend} from "@msheet/core/numeric";
import {computePivotResult, computePivotTabularLayout, createPivotGeneratedRegion, resolvePivotChartData, type PivotDefinition} from "../index";

it("projects Pivot values without grand totals using only semantic result inputs", () => {
  const fields = [{id: "region", name: "Region"}, {id: "sales", name: "Sales"}];
  const definition: PivotDefinition = {rowFieldIds: ["region"], columnFieldIds: [], filters: [],
    measures: [{id: "sum", caption: "Sales", sourceFieldId: "sales", summarizeBy: "sum"}]};
  const records = [{region: "East", sales: numberBackend.fromNumber(10)}, {region: "West", sales: numberBackend.fromNumber(20)}];
  const result = computePivotResult({fields, definition, records});
  const layout = computePivotTabularLayout({fields, definition, result});
  const source = {kind: "pivotTableResult" as const, pivotTableId: "report", orientation: "columns" as const};
  const chart = resolvePivotChartData(source, {sourceFields: null, result, layout,
    region: createPivotGeneratedRegion("reports", {row: 3, col: 2}, layout)}, numberBackend)!;
  expect(chart.categories).toEqual(["East", "West"]);
  expect(chart.series.map(series => series.values)).toEqual([[10, 20]]);
  expect(resolvePivotChartData(source, {sourceFields: null, result, layout: null, region: null}, numberBackend)).toBeNull();
});
