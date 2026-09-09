import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", ySheetId = "sheet-2", xSheetId = "sheet-3", objectId = "object-1";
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
    write: (sheetId: string, row: number, col: number, input: string) => commit({kind: "cells.write", sheetId, writes: [{row, col, input}]}),
  };
}
it("aligns differently sized explicit Scatter roles by logical position", async () => {
  for (const orientation of ["vertical", "horizontal"] as const) {
    const f = fixture();
    try {
      await f.commit({kind: "sheet.create", name: "Sheet2"});
      await f.commit({kind: "sheet.create", name: "Sheet3"});
      for (const [row, col, input] of [[5, 0, "Label"], [5, 1, "Base"], [6, 0, "A"], [6, 1, "1"],
        [7, 0, "B"], [7, 1, "2"], [8, 0, "C"], [8, 1, "3"]] as const) await f.write(sheetId, row, col, input);
      const range = (sheetId: string, logicalLength: number) => ({sheetId, range: orientation === "vertical"
        ? {start: {row: 0, col: 0}, end: {row: logicalLength - 1, col: 0}}
        : {start: {row: 0, col: 0}, end: {row: 0, col: logicalLength - 1}}});
      for (const [index, value] of [10, 20, 30].entries()) await f.write(ySheetId, orientation === "vertical" ? index : 0, orientation === "vertical" ? 0 : index, String(value));
      for (const [index, value] of [100, 200].entries()) await f.write(xSheetId, orientation === "vertical" ? index : 0, orientation === "vertical" ? 0 : index, String(value));
      await f.commit({kind: "chart.create", definition: {sheetId, name: "Chart 1", zIndex: 1,
        anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: {
          dataOptions: {includeHiddenColumns: false, includeHiddenRows: false},
          series: [{name: "Aligned", valuesSource: range(ySheetId, 3), xValuesSource: range(xSheetId, 2)}],
          source: {kind: "range", orientation: "columns", range: {start: {row: 5, col: 0}, end: {row: 8, col: 1}}, sheetId}, type: "scatter",
        }}});
      await f.commit({kind: "sheet.setAxisVisibility", sheetId: xSheetId, axis: orientation === "vertical" ? "row" : "column", writes: [{index: 0, hidden: true}]});
      const series = f.runtime.snapshot().chartData(objectId)!.series;
      expect(series.map(series => ({name: series.name, pointIndexes: series.points.map(point => point.index),
        values: series.points.map(point => point.y.numericValue), xValues: series.points.map(point => point.x?.numericValue)}))).toEqual([
        {name: "Aligned", pointIndexes: [1], values: [20], xValues: [200]},
      ]);
    } finally {f.runtime.dispose();}
  }
});
