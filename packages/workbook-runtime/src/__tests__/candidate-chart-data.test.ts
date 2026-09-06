import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readCandidateChartData } from "../read-candidate-chart-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { ChartSheetObjectSpec } from "../model/chart";
const sheetId = "sheet-1", otherId = "sheet-2", limits = resolveCalculationLimits();
const reference = (sheetId: string, col: number, end = 3) => ({sheetId, range: {start: {row: 1, col}, end: {row: end, col}}});
async function fixture() {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Other"});
  for (const id of [sheetId, otherId]) await runtime.execute({kind: "cells.write", sheetId: id, writes: [
    {row: 0, col: 0, input: "Category"}, {row: 0, col: 1, input: "Amount"}, {row: 0, col: 2, input: "Other"},
    ...[1, 2, 3].flatMap(row => [{row, col: 0, input: `Label ${row}`}, {row, col: 1, input: String(row * 10)}, {row, col: 2, input: String(row)}]),
  ]});
  return runtime;
}
const read = (runtime: WorkbookRuntime, chart: ChartSheetObjectSpec) =>
  readCandidateChartData(runtime.read().state, sheetId, chart, limits, createCalculationBudget(limits));

it("aligns multiple categorical series and labels by original positions across sheets", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}]});
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: otherId, axis: "row", writes: [{index: 2, hidden: true}]});
  const result = read(runtime, {type: "line", categorySource: reference(sheetId, 0), dataOptions: {includeHiddenRows: false},
    series: [{valuesSource: reference(sheetId, 1)}, {valuesSource: reference(otherId, 1)}]})!;
  expect(result.categories.map(c => [c.index, c.text])).toEqual([[2, "Label 3"]]);
  expect(result.series.map(s => s.points.map(p => [p.index, p.y.numericValue]))).toEqual([[[2, 30]], [[2, 30]]]);
});

it("keeps scatter alignment independent between series", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}]});
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: otherId, axis: "row", writes: [{index: 2, hidden: true}]});
  const result = read(runtime, {type: "scatter", dataOptions: {includeHiddenRows: false}, series: [
    {valuesSource: reference(sheetId, 1), xValuesSource: reference(sheetId, 2)},
    {valuesSource: reference(otherId, 1), xValuesSource: reference(otherId, 2)},
  ]})!;
  expect(result.series.map(s => s.points.map(p => [p.index, p.y.numericValue, p.x?.numericValue])))
    .toEqual([[[1, 20, 2], [2, 30, 3]], [[0, 10, 1], [2, 30, 3]]]);
});

it("generates source series, preserves stable indices and applies configured presentation", async () => {
  const runtime = await fixture();
  const source = {kind: "range" as const, orientation: "columns" as const, sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}};
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 1, hidden: true}]});
  const chart = {source, dataOptions: {includeHiddenColumns: false}, seriesStyles: [{color: "#ff0000"}, {color: "#0000ff"}]};
  const generated = read(runtime, chart)!;
  expect(generated.series.map(s => [s.sourceIndex, s.presentationIndex, s.name, s.color])).toEqual([[1, 1, "Other", "#0000ff"]]);
  const configured = read(runtime, {...chart, series: [{sourceIndex: 1, valuesSource: reference("missing", 0), name: "Override", semanticKey: "key"}]})!;
  expect(configured.series[0]).toMatchObject({sourceIndex: 1, presentationIndex: 0, name: "Override", semanticKey: "key"});
  expect(configured.series[0].points.map(p => p.y.numericValue)).toEqual([1, 2, 3]);
});

it("pads short category overrides by logical position and handles pie series selection", async () => {
  const runtime = await fixture();
  const chart: ChartSheetObjectSpec = {type: "pie", categorySource: reference(sheetId, 0, 1), series: [
    {valuesSource: reference(sheetId, 1)}, {valuesSource: reference(otherId, 1)},
  ]};
  const result = read(runtime, chart)!;
  expect(result.series).toHaveLength(1);
  expect(result.categories.map(c => [c.index, c.text])).toEqual([[0, "Label 1"], [1, "2"], [2, "3"]]);
  expect(read(runtime, {})).toBeNull();
  expect(() => read(runtime, {...chart, pivotChart: true})).toThrow("Semantic PivotChart");
});

it("reads one retained version without publishing and shares work limits across the chart", async () => {
  const runtime = await fixture(), before = runtime.read();
  const chart = {series: [{valuesSource: reference(sheetId, 1)}, {valuesSource: reference(otherId, 1)}]};
  const result = readCandidateChartData(before.state, sheetId, chart, limits, createCalculationBudget(limits))!;
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "999"}]});
  expect(result.series[0].points[0].y.numericValue).toBe(10);
  expect(Object.isFrozen(result.series[0].points[0])).toBe(true);
  expect(readCandidateChartData(before.state, sheetId, chart, limits, createCalculationBudget(limits))!.series[0].points[0].y.numericValue).toBe(10);
  const small = resolveCalculationLimits({maxCellReads: 15}), current = runtime.read();
  expect(() => readCandidateChartData(current.state, sheetId, chart, small, createCalculationBudget(small))).toThrow("Calculation limit");
  expect(runtime.read()).toBe(current);
});

it("pairs implicit scatter X categories with Y visibility across worksheets", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: otherId, axis: "row", writes: [{index: 2, hidden: true}]});
  const result = read(runtime, {type: "scatter", categorySource: reference(otherId, 2), dataOptions: {includeHiddenRows: false},
    series: [{valuesSource: reference(sheetId, 1)}]})!;
  expect(result.categories.map(c => [c.index, c.text])).toEqual([[0, "1"], [2, "3"]]);
  expect(result.series[0].points.map(p => [p.index, p.y.numericValue])).toEqual([[0, 10], [2, 30]]);
});

it("keeps fully explicit scatter XY independent of category-only visibility", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: otherId, axis: "row", writes: [{index: 2, hidden: true}]});
  const result = read(runtime, {type: "scatter", categorySource: reference(otherId, 2), dataOptions: {includeHiddenRows: false},
    series: [{valuesSource: reference(sheetId, 1), xValuesSource: reference(sheetId, 2)}]})!;
  expect(result.series[0].points.map(p => [p.index, p.x?.numericValue, p.y.numericValue])).toEqual([[0, 1, 10], [1, 2, 20], [2, 3, 30]]);
});

it("ignores unsupported pie series before reading sources or applying visibility", async () => {
  const runtime = await fixture();
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: otherId, axis: "row", writes: [{index: 2, hidden: true}]});
  const chart: ChartSheetObjectSpec = {type: "pie", categorySource: reference(sheetId, 0), dataOptions: {includeHiddenRows: false},
    series: [{valuesSource: reference(sheetId, 1)}, {valuesSource: reference(otherId, 1)}]};
  const result = read(runtime, chart)!;
  expect(result.categories.map(category => category.index)).toEqual([0, 1, 2]);
  expect(result.series[0].points.map(point => point.y.numericValue)).toEqual([10, 20, 30]);
  expect(read(runtime, {...chart, series: [chart.series![0], {valuesSource: reference("missing", 1)}]})).toEqual(result);
});

it("does not promote a later pie series when the first authored series is unresolved", async () => {
  const runtime = await fixture();
  expect(read(runtime, {type: "pie", series: [{sourceIndex: 999}, {valuesSource: reference(sheetId, 1)}]})).toBeNull();
});
