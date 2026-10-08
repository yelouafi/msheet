import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", objectId = "object-1";
it("aligns mismatched Bubble role lengths by logical point visibility", async () => {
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
    for (const [row, col, input] of [[0, 1, "10"], [1, 1, "20"], [2, 1, "30"], [4, 0, "1"], [5, 0, "2"],
      [8, 2, "100"], [9, 2, "200"], [10, 2, "300"]] as const)
      await commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit({kind: "chart.create", definition: {sheetId, name: "Chart 1", zIndex: 1,
      anchor: {cell: {row: 0, col: 4}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: {
        dataOptions: {includeHiddenRows: false}, series: [{
          bubbleSizeSource: {range: {start: {row: 8, col: 2}, end: {row: 10, col: 2}}, sheetId},
          valuesSource: {range: {start: {row: 0, col: 1}, end: {row: 2, col: 1}}, sheetId},
          xValuesSource: {range: {start: {row: 4, col: 0}, end: {row: 5, col: 0}}, sheetId},
        }], type: "bubble",
      }}});
    await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 4, hidden: true}]});
    const series = runtime.snapshot().chartData(objectId)!.series;
    expect(series).toHaveLength(1);
    expect(series[0].points.map(point => point.index)).toEqual([1]);
    expect(series[0].points.map(point => point.y.numericValue)).toEqual([20]);
    expect(series[0].points.map(point => point.x?.numericValue)).toEqual([2]);
    expect(series[0].points.map(point => point.bubbleSize?.numericValue)).toEqual([200]);
    expect(series[0].points.map(point => point.y.cell)).toEqual([{sheetId, row: 1, col: 1}]);
    expect(series[0].points.map(point => point.x?.cell)).toEqual([{sheetId, row: 5, col: 0}]);
    expect(series[0].points.map(point => point.bubbleSize?.cell)).toEqual([{sheetId, row: 9, col: 2}]);
  } finally {runtime.dispose();}
});
