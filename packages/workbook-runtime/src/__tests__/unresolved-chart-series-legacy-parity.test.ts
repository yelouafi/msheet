import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type ChartDefinition} from "../index";
const sheetId = "sheet-1", objectId = "object-1";
it("does not let an unresolved source-index series filter valid series", async () => {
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
      [0, 1, "S1 Y"], [1, 1, "100"], [2, 1, "200"], [3, 1, "300"],
      [0, 2, "S2 Y"], [1, 2, "400"], [2, 2, "500"], [3, 2, "600"],
      [0, 3, "S1 X"], [1, 3, "10"], [2, 3, "20"], [3, 3, "30"],
      [0, 4, "S1 Size"], [1, 4, "1"], [2, 4, "2"], [3, 4, "3"],
      [4, 5, "S2 Offset X"], [5, 5, "40"], [6, 5, "50"], [7, 5, "60"],
      [4, 6, "S2 Offset Size"], [5, 6, "4"], [6, 6, "5"], [7, 6, "6"]] as const)
      await commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    const reference = (row: number, col: number) => ({sheetId, range: {start: {row, col}, end: {row: row + 2, col}}});
    const source = {kind: "range" as const, orientation: "columns" as const, range: {start: {row: 0, col: 0}, end: {row: 3, col: 2}}, sheetId};
    const definition: ChartDefinition = {sheetId, name: "Chart 1", zIndex: 1,
      anchor: {cell: {row: 0, col: 8}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: {
        categorySource: reference(1, 0), dataOptions: {includeHiddenRows: false},
        series: [{bubbleSizeSource: reference(1, 4), name: "S1", sourceIndex: 0, xValuesSource: reference(1, 3)},
          {bubbleSizeSource: reference(5, 6), name: "S2", sourceIndex: 1, xValuesSource: reference(5, 5)}], source, type: "bubble",
      }};
    await commit({kind: "chart.create", definition});
    await commit({kind: "chart.update", objectId, definition: {...definition, chart: {...definition.chart,
      source: {...source, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}}}}});
    await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 6, hidden: true}]});
    const data = runtime.snapshot().chartData(objectId)!;
    expect(data.categories.map(category => category.text)).toEqual(["A", "B", "C"]);
    expect(data.series.map(series => ({name: series.name, values: series.points.map(point => point.y.numericValue),
      xValues: series.points.map(point => point.x?.numericValue), bubbleSizes: series.points.map(point => point.bubbleSize?.numericValue)}))).toEqual([
      {name: "S1", values: [100, 200, 300], xValues: [10, 20, 30], bubbleSizes: [1, 2, 3]},
    ]);
  } finally {runtime.dispose();}
});
