import { expect, it } from "vitest";
import { createWorkbookRuntime, loadWorkbookRuntime, type ChartDefinition } from "../index";
const sheetId = "sheet-1";
const definition = (chart: ChartDefinition["chart"], id = sheetId): ChartDefinition => ({sheetId: id, name: "Chart", zIndex: 0,
  anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart});

it("exposes immutable ordinary chart data through retained public snapshots and reload", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Label"}, {row: 0, col: 1, input: "Value"},
    {row: 1, col: 0, input: "A"}, {row: 1, col: 1, input: "=3*4"}, {row: 2, col: 0, input: "B"}, {row: 2, col: 1, input: "5"}]});
  expect((await runtime.execute({kind: "chart.create", definition: definition({type: "line", source: {kind: "range", sheetId,
    range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, orientation: "columns"}})})).status).toBe("committed");
  const before = runtime.snapshot(), data = before.chartData("object-1")!;
  expect(data).toMatchObject({kind: "ordinary", chartType: "line"});
  expect(data.categories).toEqual([{index: 0, text: "A", cell: {sheetId, row: 1, col: 0}}, {index: 1, text: "B", cell: {sheetId, row: 2, col: 0}}]);
  expect(data.series[0].points[0]).toEqual({index: 0, y: {numericValue: 12, value: {kind: "number", value: 12}, cell: {sheetId, row: 1, col: 1}}});
  expect(Object.isFrozen(data.series[0].points[0].y.cell)).toBe(true);
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "99"}]});
  expect(before.chartData("object-1")).toEqual(data);
  expect(runtime.snapshot().chartData("object-1")!.series[0].points[0].y.numericValue).toBe(99);
  const loaded = loadWorkbookRuntime(before.document(), {}, () => {});
  if (loaded.status !== "loaded") throw new Error("Expected load");
  expect(loaded.runtime.snapshot().chartData("object-1")).toEqual(data);
});

it("exposes semantic PivotCharts through the same sample contract and exact history", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Report"});
  const rows = [["Region", "Product", "Value"], ["East", "Apples", "10"], ["East", "Pears", "20"], ["West", "Apples", "5"]];
  await runtime.execute({kind: "cells.write", sheetId, writes: rows.flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  expect((await runtime.execute({kind: "pivot.create", name: "Sales", sheetId: "sheet-2", anchor: {row: 0, col: 0},
    source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, fieldIds: ["region", "product", "value"], refreshPolicy: "manual"},
    definition: {rowFieldIds: ["region"], columnFieldIds: ["product"], filters: [], measures: [{id: "sum", sourceFieldId: "value", caption: "Sum", summarizeBy: "sum"}]},
  })).status).toBe("committed");
  expect((await runtime.execute({kind: "chart.create", definition: definition({pivotChart: true, source: {kind: "pivotTableResult", pivotTableId: "pivot-1", orientation: "columns"}}, "sheet-2")})).status).toBe("committed");
  const before = runtime.snapshot(), data = before.chartData("object-1")!;
  expect(data).toMatchObject({kind: "pivot", pivot: {id: "pivot-1"}});
  expect(data.categories.map(c => c.text)).toEqual(["East", "West"]);
  expect(data.series.map(s => [s.name, s.points.map(p => p.y.numericValue)])).toEqual([["Apples", [10, 5]], ["Pears", [20, null]]]);
  const removed = await runtime.execute({kind: "chart.delete", objectIds: ["object-1"]});
  expect(runtime.snapshot().chartData("object-1")).toBeNull();
  expect(before.chartData("object-1")).toEqual(data);
  if (removed.status !== "committed") throw new Error("Expected delete");
  await runtime.restore(removed.commit.history, "undo");
  expect(runtime.snapshot().chartData("object-1")).toEqual(data);
  const loaded = loadWorkbookRuntime(before.document(), {}, () => {});
  if (loaded.status !== "loaded") throw new Error("Expected load");
  expect(loaded.runtime.snapshot().chartData("object-1")).toEqual(data);
});

it("returns unresolved identities without publishing or exposing implementation state", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "chart.create", definition: definition({type: "column"})});
  const snapshot = runtime.snapshot(), revision = snapshot.revision;
  expect(snapshot.chartData("object-1")).toBeNull();
  expect(snapshot.chartData("constructor")).toBeNull();
  expect(snapshot.chartData("missing")).toBeNull();
  expect(runtime.snapshot().revision).toBe(revision);
  expect(() => snapshot.chartData(null as unknown as string)).toThrow("chart identity");
});

it("reads irregular range membership with null origins instead of gap-cell values", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Category"}, {row: 0, col: 1, input: "Amount"}, {row: 0, col: 2, input: "Other"},
    {row: 1, col: 0, input: "A"}, {row: 1, col: 1, input: "3"}, {row: 1, col: 2, input: "30"},
    {row: 2, col: 0, input: "B"}, {row: 2, col: 1, input: "5"}, {row: 2, col: 2, input: "9999"}]});
  const source = {kind: "range" as const, sheetId, orientation: "columns" as const, areas: [
    {start: {row: 0, col: 0}, end: {row: 1, col: 2}}, {start: {row: 2, col: 0}, end: {row: 2, col: 1}},
  ]};
  expect((await runtime.execute({kind: "chart.create", definition: definition({source})})).status).toBe("committed");
  const before = runtime.snapshot(), data = before.chartData("object-1")!;
  expect(data.series.map(s => s.points.map(p => p.y.numericValue))).toEqual([[3, 5], [30, null]]);
  expect(data.series[1].points[1].y).toEqual({value: null, numericValue: null, cell: null});
  expect(data.categories.map(c => c.text)).toEqual(["A", "B"]);
  const loaded = loadWorkbookRuntime(before.document(), {}, () => {});
  if (loaded.status !== "loaded") throw new Error("Expected load");
  expect(loaded.runtime.snapshot().chartData("object-1")).toEqual(data);
  await runtime.execute({kind: "chart.create", definition: definition({source: {...source, orientation: "rows"}})});
  const transposed = runtime.snapshot().chartData("object-2")!;
  expect(transposed.categories.map(c => c.text)).toEqual(["Amount", "Other"]);
  expect(transposed.series.map(series => series.points.map(p => p.y.numericValue))).toEqual([[3, 30], [5, null]]);
  expect(transposed.series[1].points[1].y.cell).toBeNull();
});

it("preserves ordered irregular named blocks and absent origins in both orientations", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Other"});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Category"}, {row: 0, col: 1, input: "Amount"},
    {row: 1, col: 0, input: "A"}, {row: 1, col: 1, input: "3"}]});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 4, col: 2, input: "B"}, {row: 4, col: 3, input: "9999"}]});
  await runtime.execute({kind: "name.setFormula", sheetId, name: "Data", baseCell: {row: 0, col: 0},
    refersTo: "=(Sheet1!$A$1:$B$2,Other!$C$5,Sheet1!$A$2:$B$2)"});
  await runtime.execute({kind: "chart.create", definition: definition({source: {kind: "namedRange", name: "Data", orientation: "columns"}})});
  const before = runtime.snapshot(), data = before.chartData("object-1")!;
  expect(data.categories.map(c => c.text)).toEqual(["A", "B", "A"]);
  expect(data.series[0].points.map(p => p.y.numericValue)).toEqual([3, null, 3]);
  expect(data.series[0].points[1].y.cell).toBeNull();
  expect(data.categories[1].cell).toEqual({sheetId: "sheet-2", row: 4, col: 2});
  await runtime.execute({kind: "name.setFormula", sheetId, name: "Data", baseCell: {row: 0, col: 0},
    refersTo: "=(Sheet1!$A$1:$B$2,Other!$C$5,Sheet1!$B$1:$B$2)"});
  await runtime.execute({kind: "chart.create", definition: definition({source: {kind: "namedRange", name: "Data", orientation: "rows"}})});
  const transposed = runtime.snapshot().chartData("object-2")!;
  expect(transposed.categories.map(c => c.text)).toEqual(["Amount", "B", "Amount"]);
  expect(transposed.series[0].points.map(p => p.y.numericValue)).toEqual([3, null, 3]);
  expect(transposed.series[0].points[1].y.cell).toBeNull();
  expect(before.chartData("object-1")).toEqual(data);
  const loaded = loadWorkbookRuntime(before.document(), {}, () => {});
  if (loaded.status !== "loaded") throw new Error("Expected load");
  expect(loaded.runtime.snapshot().chartData("object-1")).toEqual(data);
});

it("keeps pie slices independent of hidden samples in unsupported later series", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Unused"});
  for (const id of [sheetId, "sheet-2"]) await runtime.execute({kind: "cells.write", sheetId: id,
    writes: [10, 20, 30].map((value, row) => ({row, col: 0, input: String(value)}))});
  const reference = (id: string) => ({sheetId: id, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}});
  expect((await runtime.execute({kind: "chart.create", definition: definition({type: "pie", dataOptions: {includeHiddenRows: false},
    series: [{valuesSource: reference(sheetId)}, {valuesSource: reference("sheet-2")}]})})).status).toBe("committed");
  const before = runtime.snapshot(), expected = before.chartData("object-1");
  expect(expected?.series[0].points.map(point => point.y.numericValue)).toEqual([10, 20, 30]);
  await runtime.execute({kind: "sheet.setAxisVisibility", sheetId: "sheet-2", axis: "row", writes: [{index: 1, hidden: true}]});
  expect(runtime.snapshot().chartData("object-1")).toEqual(expected);
  const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {});
  if (loaded.status !== "loaded") throw new Error("Expected load");
  expect(loaded.runtime.snapshot().chartData("object-1")).toEqual(expected);
  expect(before.chartData("object-1")).toEqual(expected);
});
