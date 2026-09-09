import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type ChartDefinition} from "../index";
const sheetId = "sheet-1", objectId = "object-1";
function fixture() {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot(), result = await runtime.execute(command);
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect(runtime.snapshot().chartData(objectId)).toEqual(before.chartData(objectId));
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after.document());
    expect(runtime.snapshot().chartData(objectId)).toEqual(after.chartData(objectId));
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      expect(loaded.runtime.snapshot().chartData(objectId)).toEqual(after.chartData(objectId));
      expect(loaded.runtime.snapshot().chartSeriesDefinitions(objectId)).toEqual(after.chartSeriesDefinitions(objectId));
    } finally {loaded.runtime.dispose();}
  }
  return {runtime, commit,
    write: (row: number, col: number, input: string) => commit({kind: "cells.write", sheetId, writes: [{row, col, input}]}),
  };
}
function definition(chart: ChartDefinition["chart"]): ChartDefinition {
  return {sheetId, name: "Chart 1", zIndex: 1, anchor: {cell: {row: 0, col: 6}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart};
}
it("infers one Bubble series from label, X, Y, and size columns", async () => {
  const f = fixture();
  try {
    for (const [row, col, input] of [[0, 0, "Bank"], [0, 1, "Balance"], [0, 2, "Cost"], [0, 3, "Unique"],
      [1, 0, "BP"], [1, 1, "200000"], [1, 2, "167000"], [1, 3, "200"],
      [2, 0, "AWB"], [2, 1, "300000"], [2, 2, "267000"], [2, 3, "400"]] as const) await f.write(row, col, input);
    const chart = {type: "bubble" as const, source: {kind: "range" as const, orientation: "columns" as const,
      range: {start: {row: 0, col: 0}, end: {row: 2, col: 3}}, sheetId}};
    await f.commit({kind: "chart.create", definition: definition(chart)});
    const data = f.runtime.snapshot().chartData(objectId)!;
    expect(data.categories.map(category => category.text)).toEqual(["BP", "AWB"]);
    expect(data.series).toMatchObject([{name: "Cost", sourceIndex: 1}]);
    const points = data.series[0].points;
    expect(points.map(point => point.y.numericValue)).toEqual([167000, 267000]);
    expect(points.map(point => point.x?.numericValue)).toEqual([200000, 300000]);
    expect(points.map(point => point.bubbleSize?.numericValue)).toEqual([200, 400]);
    expect(points.map(point => point.y.cell)).toEqual([{sheetId, row: 1, col: 2}, {sheetId, row: 2, col: 2}]);
    expect(points.map(point => point.x?.cell)).toEqual([{sheetId, row: 1, col: 1}, {sheetId, row: 2, col: 1}]);
    expect(points.map(point => point.bubbleSize?.cell)).toEqual([{sheetId, row: 1, col: 3}, {sheetId, row: 2, col: 3}]);
    await f.commit({kind: "chart.update", objectId, definition: definition({...chart, type: "column"})});
    expect(f.runtime.snapshot().object(objectId)?.chart?.series).toBeUndefined();
    expect(f.runtime.snapshot().chartData(objectId)?.series.map(series => series.name)).toEqual(["Balance", "Cost", "Unique"]);
  } finally {f.runtime.dispose();}
});
it("infers one Bubble series from transposed label, X, Y, and size rows", async () => {
  const f = fixture();
  try {
    for (const [row, col, input] of [[0, 1, "BP"], [0, 2, "AWB"], [0, 3, "Deel"],
      [1, 0, "Balance"], [1, 1, "200000"], [1, 2, "300000"], [1, 3, "262500"],
      [2, 0, "Cost"], [2, 1, "167000"], [2, 2, "267000"], [2, 3, "229500"],
      [3, 0, "Unique"], [3, 1, "200"], [3, 2, "400"], [3, 3, "556"]] as const) await f.write(row, col, input);
    await f.commit({kind: "chart.create", definition: definition({dataOptions: {includeHiddenColumns: false},
      source: {kind: "range", orientation: "rows", range: {start: {row: 0, col: 0}, end: {row: 3, col: 3}}, sheetId}, type: "bubble"})});
    await f.commit({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 2, hidden: true}]});
    const data = f.runtime.snapshot().chartData(objectId)!;
    expect(data.categories.map(category => category.text)).toEqual(["BP", "Deel"]);
    expect(data.series).toMatchObject([{name: "Cost", sourceIndex: 1}]);
    const points = data.series[0].points;
    expect(points.map(point => point.y.numericValue)).toEqual([167000, 229500]);
    expect(points.map(point => point.x?.numericValue)).toEqual([200000, 262500]);
    expect(points.map(point => point.bubbleSize?.numericValue)).toEqual([200, 556]);
    expect(points.map(point => point.y.cell)).toEqual([{sheetId, row: 2, col: 1}, {sheetId, row: 2, col: 3}]);
    expect(points.map(point => point.x?.cell)).toEqual([{sheetId, row: 1, col: 1}, {sheetId, row: 1, col: 3}]);
    expect(points.map(point => point.bubbleSize?.cell)).toEqual([{sheetId, row: 3, col: 1}, {sheetId, row: 3, col: 3}]);
  } finally {f.runtime.dispose();}
});
