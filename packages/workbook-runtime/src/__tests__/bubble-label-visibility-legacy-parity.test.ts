import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", objectId = "object-1";
async function fixture(withOffsetCategories = false) {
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
  const write = (row: number, col: number, input: string) => commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
  try {
    for (const [row, col, input] of [[0, 0, "Bank"], [0, 1, "Balance"], [0, 2, "Cost"], [0, 3, "Unique"],
      [1, 0, "BP"], [1, 1, "200000"], [1, 2, "167000"], [1, 3, "200"],
      [2, 0, "AWB"], [2, 1, "300000"], [2, 2, "267000"], [2, 3, "400"],
      [3, 0, "Deel"], [3, 1, "262500"], [3, 2, "229500"], [3, 3, "556"]] as const) await write(row, col, input);
    await commit({kind: "chart.create", definition: {sheetId, name: "Chart 1", zIndex: 1,
      anchor: {cell: {row: 0, col: 6}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: {
        dataOptions: {includeHiddenColumns: false, includeHiddenRows: false},
        source: {kind: "range", orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 3, col: 3}}, sheetId}, type: "bubble",
        ...(withOffsetCategories ? {categorySource: {sheetId, range: {start: {row: 5, col: 5}, end: {row: 7, col: 5}}}} : {}),
      }}});
  } catch (error) {runtime.dispose(); throw error;}
  return {runtime, write, commit, data: () => {
    const data = runtime.snapshot().chartData(objectId)!;
    return {categories: data.categories.map(category => category.text), series: data.series.map(series => ({
      name: series.name, sourceIndex: series.sourceIndex, values: series.points.map(point => point.y.numericValue),
      xValues: series.points.map(point => point.x?.numericValue), bubbleSizes: series.points.map(point => point.bubbleSize?.numericValue),
    }))};
  }};
}
it("keeps implicit Bubble roles durable across hidden headers, labels, and offset categories", async () => {
  for (const axis of ["row", "column"] as const) {
    const f = await fixture();
    try {
      await f.commit({kind: "sheet.setAxisVisibility", sheetId, axis, writes: [{index: 0, hidden: true}]});
      expect(f.data()).toEqual({categories: ["BP", "AWB", "Deel"], series: [{name: "Cost", sourceIndex: 1,
        values: [167000, 267000, 229500], xValues: [200000, 300000, 262500], bubbleSizes: [200, 400, 556]}]});
    } finally {f.runtime.dispose();}
  }
  const f = await fixture(true);
  try {
    for (const [row, input] of [[5, "Alpha"], [6, "Beta"], [7, "Gamma"]] as const) await f.write(row, 5, input);
    await f.commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 2, hidden: true}]});
    expect(f.data()).toMatchObject({categories: ["Alpha", "Gamma"], series: [{
      values: [167000, 229500], xValues: [200000, 262500], bubbleSizes: [200, 556],
    }]});
  } finally {f.runtime.dispose();}
});
