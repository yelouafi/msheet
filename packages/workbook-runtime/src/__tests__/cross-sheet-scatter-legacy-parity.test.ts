import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", secondId = "sheet-2", objectId = "object-1";
it("keeps explicit cross-sheet Scatter visibility local to each series", async () => {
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
  const visibility = (row: number, hidden: boolean) => commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: row, hidden}]});
  const series = () => runtime.snapshot().chartData(objectId)!.series.map(series => ({name: series.name,
    pointIndexes: series.points.map(point => point.index), values: series.points.map(point => point.y.numericValue),
    xValues: series.points.map(point => point.x?.numericValue)}));
  try {
    await commit({kind: "sheet.create", name: "Sheet2"});
    for (const [row, col, input] of [
      [5, 0, "Label"], [5, 1, "Base"], [6, 0, "A"], [6, 1, "1"], [7, 0, "B"], [7, 1, "2"], [8, 0, "C"], [8, 1, "3"],
      [0, 0, "10"], [1, 0, "20"], [2, 0, "30"], [0, 1, "1"], [1, 1, "2"], [2, 1, "3"],
    ] as const) await write(sheetId, row, col, input);
    for (const [row, col, input] of [[0, 0, "100"], [1, 0, "200"], [2, 0, "300"], [0, 1, "11"], [1, 1, "12"], [2, 1, "13"]] as const)
      await write(secondId, row, col, input);
    const reference = (sheetId: string, col: number) => ({sheetId, range: {start: {row: 0, col}, end: {row: 2, col}}});
    await commit({kind: "chart.create", definition: {sheetId, name: "Chart 1", zIndex: 1,
      anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: {
        dataOptions: {includeHiddenRows: false},
        series: [{name: "First", valuesSource: reference(sheetId, 0), xValuesSource: reference(sheetId, 1)},
          {name: "Second", valuesSource: reference(secondId, 0), xValuesSource: reference(secondId, 1)}],
        source: {kind: "range", orientation: "columns", range: {start: {row: 5, col: 0}, end: {row: 8, col: 1}}, sheetId}, type: "scatter",
      }}});
    await visibility(7, true);
    expect(series()).toMatchObject([
      {name: "First", pointIndexes: [0, 1, 2], values: [10, 20, 30]},
      {name: "Second", pointIndexes: [0, 1, 2], values: [100, 200, 300]},
    ]);
    await visibility(7, false);
    await visibility(1, true);
    expect(runtime.snapshot().chartData(objectId)!.categories.map(category => category.text)).toEqual(["A", "B", "C"]);
    expect(series()).toEqual([
      {name: "First", pointIndexes: [0, 2], values: [10, 30], xValues: [1, 3]},
      {name: "Second", pointIndexes: [0, 1, 2], values: [100, 200, 300], xValues: [11, 12, 13]},
    ]);
  } finally {runtime.dispose();}
});
