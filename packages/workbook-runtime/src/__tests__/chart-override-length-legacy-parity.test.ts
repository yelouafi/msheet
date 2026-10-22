import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type ChartDefinition} from "../index";
const sheetId = "sheet-1", objectId = "object-1";
it("pads and truncates chart category and series overrides of mismatched length", async () => {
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
  try {
    for (const [row, col, input] of [[0, 0, "Month"], [0, 1, "Revenue"], [1, 0, "Jan"], [1, 1, "10"],
      [2, 0, "Feb"], [2, 1, "15"], [3, 0, "Mar"], [3, 1, "20"], [1, 3, "North"],
      [1, 4, "12"], [2, 4, "18"], [3, 4, "25"], [4, 4, "31"]] as const)
      await commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    const definition: ChartDefinition = {sheetId, name: "Chart 1", zIndex: 1,
      anchor: {cell: {row: 0, col: 6}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: {
        categorySource: {range: {start: {row: 1, col: 3}, end: {row: 1, col: 3}}, sheetId},
        series: [{sourceLine: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 4, col: 1}}}}, {valuesSource: {range: {start: {row: 1, col: 4}, end: {row: 4, col: 4}}, sheetId}}],
        source: {kind: "range", orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, sheetId},
      }};
    await commit({kind: "chart.create", definition});
    const data = runtime.snapshot().chartData(objectId)!;
    expect(data.categories.map(category => category.text)).toEqual(["North", "2", "3"]);
    expect(data.series[0].points.map(point => point.y.numericValue)).toEqual([10, 15, 20]);
    expect(data.series[1].points.map(point => point.y.numericValue)).toEqual([12, 18, 25, 31]);
    await commit({kind: "chart.update", objectId, definition: {...definition, chart: {...definition.chart,
      categorySource: {range: {start: {row: 1, col: 4}, end: {row: 4, col: 4}}, sheetId}}}});
    expect(runtime.snapshot().chartData(objectId)!.categories.map(category => category.text)).toEqual(["12", "18", "25"]);
  } finally {runtime.dispose();}
});
