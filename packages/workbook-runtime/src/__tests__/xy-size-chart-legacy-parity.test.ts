import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", objectId = "object-1";
it("resolves independent series X, Y, and bubble-size references", async () => {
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
    for (const [row, col, input] of [
      [0, 0, "Category"], [0, 1, "Base"], [1, 0, "A"], [1, 1, "1"], [2, 0, "B"], [2, 1, "2"],
      [0, 3, "X"], [1, 3, "10"], [2, 3, "20"], [0, 4, "Y"], [1, 4, "30"], [2, 4, "40"],
      [0, 5, "Size"], [1, 5, "5"], [2, 5, "8"],
    ] as const) await commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    const reference = (col: number) => ({sheetId, range: {start: {row: 1, col}, end: {row: 2, col}}});
    await commit({kind: "chart.create", definition: {
      sheetId, name: "Chart 1", zIndex: 1, anchor: {cell: {row: 0, col: 7}, offsetX: 0, offsetY: 0, width: 360, height: 240},
      chart: {
        series: [{axisGroup: "secondary", bubbleSizeSource: reference(5), chartType: "scatter",
          nameSource: {cell: {row: 0, col: 4}, sheetId}, valuesSource: reference(4), xValuesSource: reference(3)}],
        source: {kind: "range", orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, sheetId},
      },
    }});
    const series = runtime.snapshot().chartData(objectId)!.series;
    expect(series).toHaveLength(1);
    expect(series[0]).toMatchObject({axisGroup: "secondary", chartType: "scatter", name: "Y"});
    expect(series[0].points.map(point => point.y.numericValue)).toEqual([30, 40]);
    expect(series[0].points.map(point => point.x?.numericValue)).toEqual([10, 20]);
    expect(series[0].points.map(point => point.bubbleSize?.numericValue)).toEqual([5, 8]);
    expect(series.map(series => series.points.map(point => point.y.cell))).toEqual([[{sheetId, row: 1, col: 4}, {sheetId, row: 2, col: 4}]]);
    expect(series.map(series => series.points.map(point => point.x?.cell))).toEqual([[{sheetId, row: 1, col: 3}, {sheetId, row: 2, col: 3}]]);
    expect(series.map(series => series.points.map(point => point.bubbleSize?.cell))).toEqual([[{sheetId, row: 1, col: 5}, {sheetId, row: 2, col: 5}]]);
  } finally {runtime.dispose();}
});
