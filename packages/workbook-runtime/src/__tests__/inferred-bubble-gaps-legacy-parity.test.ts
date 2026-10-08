import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type ChartDefinition} from "../index";
const sheetId = "sheet-1", objectId = "object-1";
it("keeps inferred Bubble roles aligned across hidden and filtered row gaps", async () => {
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
  const assertData = () => {
    const data = runtime.snapshot().chartData(objectId)!;
    expect(data.categories.map(category => category.text)).toEqual(["BP", "Deel"]);
    expect(data.series).toHaveLength(1);
    const points = data.series[0].points;
    expect(points.map(point => point.y.numericValue)).toEqual([167000, 229500]);
    expect(points.map(point => point.x?.numericValue)).toEqual([200000, 262500]);
    expect(points.map(point => point.bubbleSize?.numericValue)).toEqual([200, 556]);
    expect(points.map(point => point.y.cell)).toEqual([{sheetId, row: 1, col: 2}, {sheetId, row: 3, col: 2}]);
    expect(points.map(point => point.x?.cell)).toEqual([{sheetId, row: 1, col: 1}, {sheetId, row: 3, col: 1}]);
    expect(points.map(point => point.bubbleSize?.cell)).toEqual([{sheetId, row: 1, col: 3}, {sheetId, row: 3, col: 3}]);
  };
  try {
    for (const [row, col, input] of [[0, 0, "Bank"], [0, 1, "Balance"], [0, 2, "Cost"], [0, 3, "Unique"],
      [1, 0, "BP"], [1, 1, "200000"], [1, 2, "167000"], [1, 3, "200"],
      [2, 0, "AWB"], [2, 1, "300000"], [2, 2, "267000"], [2, 3, "400"],
      [3, 0, "Deel"], [3, 1, "262500"], [3, 2, "229500"], [3, 3, "556"]] as const)
      await commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    const definition: ChartDefinition = {sheetId, name: "Chart 1", zIndex: 1,
      anchor: {cell: {row: 0, col: 6}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: {
        dataOptions: {includeHiddenRows: false},
        source: {kind: "range", orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 3, col: 3}}, sheetId}, type: "bubble",
      }};
    await commit({kind: "chart.create", definition});
    await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 2, hidden: true}]});
    assertData();
    await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 2, hidden: false}]});
    await commit({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 3, col: 3}},
      hasHeaders: true, criteria: {0: {type: "oneOf", values: ["BP", "Deel"]}}});
    await commit({kind: "chart.update", objectId, definition: {...definition, chart: {...definition.chart, dataOptions: {includeFilteredRows: false}}}});
    assertData();
  } finally {runtime.dispose();}
});
