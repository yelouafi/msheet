import { expect, it } from "vitest";
import { createWorkbookRuntime, type ChartDefinition, type WorkbookChartProjection } from "../index";
const sheetId = "sheet-1";
const definition = (chart: ChartDefinition["chart"]): ChartDefinition => ({sheetId, name: "Chart", zIndex: 0,
  anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart});

it("exposes hidden source series from the same snapshot without changing authored options or publishing", async () => {
  const commits: unknown[] = [], runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  runtime.subscribe(commit => commits.push(commit));
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Label"}, {row: 0, col: 1, input: "Revenue"}, {row: 0, col: 2, input: "Cost"},
    {row: 1, col: 0, input: "A"}, {row: 1, col: 1, input: "10"}, {row: 1, col: 2, input: "4"},
  ]});
  await runtime.execute({kind: "chart.create", definition: definition({source: {kind: "range", sheetId, orientation: "columns",
    range: {start: {row: 0, col: 0}, end: {row: 1, col: 2}}}, dataOptions: {includeHiddenColumns: false}})});
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 1, hidden: true}]});
  const snapshot = runtime.snapshot(), document = snapshot.document(), count = commits.length;
  expect(snapshot.chartData("object-1")?.series.map(s => s.sourceIndex)).toEqual([1]);
  const full = snapshot.chartData("object-1", "unfiltered")!;
  expect(full.series.map(s => [s.sourceIndex, s.presentationIndex, s.name, s.points[0].y.numericValue])).toEqual([
    [0, 0, "Revenue", 10], [1, 1, "Cost", 4],
  ]);
  expect(Object.isFrozen(full.series[0].points)).toBe(true);
  expect(snapshot.document()).toEqual(document);
  expect(runtime.snapshot()).toBe(snapshot);
  expect(commits).toHaveLength(count);
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "99"}]});
  expect(snapshot.chartData("object-1", "unfiltered")).toEqual(full);
  expect(runtime.snapshot().chartData("object-1", "unfiltered")!.series[0].points[0].y.numericValue).toBe(99);
});

it("restores all implicit bubble samples without redefining their roles", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [["1", "10", "100"], ["2", "20", "200"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  await runtime.execute({kind: "chart.create", definition: definition({type: "bubble", source: {kind: "range", sheetId, orientation: "columns",
    range: {start: {row: 0, col: 0}, end: {row: 1, col: 2}}}, dataOptions: {includeHiddenRows: false}})});
  const expected = runtime.snapshot().chartData("object-1");
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 0, hidden: true}]});
  expect(runtime.snapshot().chartData("object-1")!.series[0].points.map(p => p.index)).toEqual([1]);
  expect(runtime.snapshot().chartData("object-1", "unfiltered")).toEqual(expected);
});

it("rejects invalid projection requests before looking up objects", () => {
  const snapshot = createWorkbookRuntime({}, () => {}).snapshot();
  expect(snapshot.chartData("missing", "unfiltered")).toBeNull();
  expect(() => snapshot.chartData("missing", "all" as WorkbookChartProjection)).toThrow("chart projection");
});

it("projects retained PivotChart results without refreshing their source", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  await runtime.execute({kind: "cells.write", sheetId, writes: [["Region", "Value"], ["East", "10"], ["West", "20"]]
    .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: "sheet-2", anchor: {row: 0, col: 0},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: ["region", "value"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "value", caption: "Sum", summarizeBy: "sum"}]},
  })).status).toBe("committed");
  await runtime.execute({kind: "chart.create", definition: {...definition({pivotChart: true,
    source: {kind: "pivotTableResult", pivotTableId: "pivot-1", orientation: "columns"}, dataOptions: {includeHiddenRows: false}}), sheetId: "sheet-2"}});
  const full = runtime.snapshot().chartData("object-1", "unfiltered")!;
  expect(full.kind).toBe("pivot");
  const cell = full.series[0].points[0].y.cell!;
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: cell.sheetId, axis: "row", writes: [{index: cell.row, hidden: true}]});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "99"}]});
  expect(runtime.snapshot().chartData("object-1")!.categories).toHaveLength(1);
  const unfiltered = runtime.snapshot().chartData("object-1", "unfiltered")!;
  expect(unfiltered.categories).toEqual(full.categories);
  expect(unfiltered.series).toEqual(full.series);
  expect(unfiltered.pivot?.resultRevision).toBe(full.pivot?.resultRevision);
});
