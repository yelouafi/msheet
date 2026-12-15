import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type ChartDefinition} from "../index";
const sheetId = "sheet-1", objectId = "object-1";
const reference = (col: number) => ({sheetId, range: {start: {row: 1, col}, end: {row: 2, col}}});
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
    chart: (row: number, col: number, chart: ChartDefinition["chart"]) => commit({kind: "chart.create", definition: {
      sheetId, name: "Chart 1", zIndex: 1, anchor: {cell: {row, col}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart,
    }}),
    hide: () => commit({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 1, hidden: true}]}),
  };
}
it("retains configured Scatter presentation identity when an earlier series is hidden", async () => {
  const f = fixture();
  try {
    for (const [row, col, input] of [
      [0, 0, "Label"], [0, 1, "Y1"], [0, 2, "Y2"], [0, 3, "X1"], [0, 4, "X2"],
      [1, 0, "A"], [1, 1, "10"], [1, 2, "100"], [1, 3, "1"], [1, 4, "11"],
      [2, 0, "B"], [2, 1, "20"], [2, 2, "200"], [2, 3, "2"], [2, 4, "12"],
    ] as const) await f.write(row, col, input);
    await f.chart(0, 6, {dataOptions: {includeHiddenColumns: false},
      series: [{name: "First", sourceLine: reference(1), xValuesSource: reference(3)}, {name: "Second", sourceLine: reference(2), xValuesSource: reference(4)}],
      source: {kind: "range", orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, sheetId}, type: "scatter"});
    await f.hide();
    const series = f.runtime.snapshot().chartData(objectId)!.series;
    expect(series).toMatchObject([{name: "Second", presentationIndex: 1, sourceIndex: 1}]);
    expect(series[0].points.map(point => point.y.numericValue)).toEqual([100, 200]);
    expect(series[0].points.map(point => point.x?.numericValue)).toEqual([11, 12]);
  } finally {f.runtime.dispose();}
});
it("retains explicit Line and Area presentation identity when an earlier range is hidden", async () => {
  for (const type of ["line", "area"] as const) {
    const f = fixture();
    try {
      for (const [row, col, input] of [
        [0, 0, "Category"], [0, 1, "Hidden"], [0, 2, "Visible"], [0, 3, "Source"],
        [1, 0, "A"], [1, 1, "10"], [1, 2, "30"], [1, 3, "1"],
        [2, 0, "B"], [2, 1, "20"], [2, 2, "40"], [2, 3, "2"],
      ] as const) await f.write(row, col, input);
      await f.chart(5, 0, {categorySource: reference(0), dataOptions: {includeHiddenColumns: false},
        series: [{name: "Hidden", valuesSource: reference(1)}, {name: "Visible", valuesSource: reference(2)}],
        source: {kind: "range", orientation: "columns", range: {start: {row: 0, col: 3}, end: {row: 2, col: 3}}, sheetId}, type});
      await f.hide();
      const series = f.runtime.snapshot().chartData(objectId)!.series;
      expect(series).toMatchObject([{name: "Visible", presentationIndex: 1}]);
      expect(series[0].points.map(point => point.y.numericValue)).toEqual([30, 40]);
    } finally {f.runtime.dispose();}
  }
});
