import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", secondId = "sheet-2", objectId = "object-1";
it("keeps source-less cross-sheet Bubble visibility masks local to each series", async () => {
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
  const write = (sheetId: string, row: number, col: number, input: string) => commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
  const hide = (row: number) => commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: row, hidden: true}]});
  const series = () => runtime.snapshot().chartData(objectId)!.series.map(series => ({name: series.name,
    values: series.points.map(point => point.y.numericValue), xValues: series.points.map(point => point.x?.numericValue),
    bubbleSizes: series.points.map(point => point.bubbleSize?.numericValue)}));
  try {
    await commit({kind: "sheet.create", name: "Sheet2"});
    for (const [row, x, y, size] of [[0, "1", "10", "100"], [1, "2", "20", "200"], [2, "3", "30", "300"]] as const) {
      await write(sheetId, row, 0, x); await write(sheetId, row, 1, y); await write(sheetId, row, 2, size);
      await write(secondId, row, 0, x); await write(secondId, row, 1, y); await write(secondId, row, 2, size);
    }
    const reference = (sheetId: string, col: number) => ({sheetId, range: {start: {row: 0, col}, end: {row: 2, col}}});
    const createSeries = (sheetId: string, name: string) => ({name, valuesSource: reference(sheetId, 1), xValuesSource: reference(sheetId, 0), bubbleSizeSource: reference(sheetId, 2)});
    await commit({kind: "chart.create", definition: {sheetId, name: "Chart 1", zIndex: 1,
      anchor: {cell: {row: 0, col: 4}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: {
        dataOptions: {includeHiddenRows: false}, series: [createSeries(sheetId, "First"), createSeries(secondId, "Second")], type: "bubble",
      }}});
    await hide(1);
    expect(series()).toEqual([
      {name: "First", values: [10, 30], xValues: [1, 3], bubbleSizes: [100, 300]},
      {name: "Second", values: [10, 20, 30], xValues: [1, 2, 3], bubbleSizes: [100, 200, 300]},
    ]);
    await hide(0); await hide(2);
    expect(series()).toEqual([{name: "Second", values: [10, 20, 30], xValues: [1, 2, 3], bubbleSizes: [100, 200, 300]}]);
  } finally {runtime.dispose();}
});
