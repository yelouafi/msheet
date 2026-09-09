import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", objectId = "object-1";
it("does not let an omitted series filter visible series", async () => {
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
    for (const [row, col, input] of [[0, 0, "Category"], [1, 0, "A"], [2, 0, "B"], [3, 0, "C"],
      [0, 1, "S1 X"], [1, 1, "10"], [2, 1, "20"], [3, 1, "30"],
      [0, 2, "S1 Y"], [1, 2, "100"], [2, 2, "200"], [3, 2, "300"],
      [0, 3, "S1 Size"], [1, 3, "1"], [2, 3, "2"], [3, 3, "3"],
      [0, 4, "S2 X"], [1, 4, "40"], [2, 4, "50"], [3, 4, "60"],
      [0, 5, "S2 Y"], [1, 5, "400"], [2, 5, "500"], [3, 5, "600"],
      [0, 6, "S2 Size"], [1, 6, "4"], [2, 6, "5"], [3, 6, "6"],
      [4, 7, "S1 Offset X"], [5, 7, "10"], [6, 7, "20"], [7, 7, "30"]] as const)
      await commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    const reference = (row: number, col: number) => ({sheetId, range: {start: {row, col}, end: {row: row + 2, col}}});
    await commit({kind: "chart.create", definition: {sheetId, name: "Chart 1", zIndex: 1,
      anchor: {cell: {row: 0, col: 8}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: {
        categorySource: reference(1, 0), dataOptions: {includeHiddenColumns: false, includeHiddenRows: false},
        series: [{bubbleSizeSource: reference(1, 3), name: "S1", valuesSource: reference(1, 2), xValuesSource: reference(5, 7)},
          {bubbleSizeSource: reference(1, 6), name: "S2", valuesSource: reference(1, 5), xValuesSource: reference(1, 4)}],
        source: {kind: "range", orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, sheetId}, type: "bubble",
      }}});
    await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 2, hidden: true}]});
    await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 6, hidden: true}]});
    const data = runtime.snapshot().chartData(objectId)!;
    expect(data.categories.map(category => category.text)).toEqual(["A", "B", "C"]);
    expect(data.series.map(series => ({name: series.name, values: series.points.map(point => point.y.numericValue),
      xValues: series.points.map(point => point.x?.numericValue), bubbleSizes: series.points.map(point => point.bubbleSize?.numericValue)}))).toEqual([
      {name: "S2", values: [400, 500, 600], xValues: [40, 50, 60], bubbleSizes: [4, 5, 6]},
    ]);
  } finally {runtime.dispose();}
});
