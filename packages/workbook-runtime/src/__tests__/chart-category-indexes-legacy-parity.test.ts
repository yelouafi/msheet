import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type ChartDefinition} from "../index";
const sheetId = "sheet-1", objectId = "object-1";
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
    visibility: (hidden: boolean) => commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 2, hidden}]}),
    chart: (endRow: number, options: NonNullable<ChartDefinition["chart"]>["dataOptions"], type: "column" | "pie") => commit({kind: "chart.create", definition: {
      sheetId, name: "Chart 1", zIndex: 1, anchor: {cell: {row: 0, col: 4}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: {
        dataOptions: options, source: {kind: "range", orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: endRow, col: 1}}, sheetId}, type,
      }}}),
    data: () => {
      const data = runtime.snapshot().chartData(objectId)!;
      return {categories: data.categories.map(category => category.text), categoryIndexes: data.categories.map(category => category.index),
        series: data.series.map(series => ({values: series.points.map(point => point.y.numericValue)}))};
    },
  };
}
it("can omit manually hidden rows from chart source resolution", async () => {
  const f = fixture();
  try {
    for (const [row, col, input] of [[0, 0, "Month"], [0, 1, "Revenue"], [1, 0, "Jan"], [1, 1, "10"], [2, 0, "Feb"], [2, 1, "15"]] as const) await f.write(row, col, input);
    await f.visibility(true);
    await f.chart(2, {includeHiddenRows: false}, "column");
    expect(f.data()).toEqual({categories: ["Jan"], categoryIndexes: [0], series: [{values: [10]}]});
  } finally {f.runtime.dispose();}
});
it("retains logical category indexes across hidden and filtered middle rows", async () => {
  const f = fixture();
  try {
    for (const [row, col, input] of [[0, 0, "Category"], [0, 1, "Sales"], [1, 0, "A"], [1, 1, "10"],
      [2, 0, "B"], [2, 1, "20"], [3, 0, "C"], [3, 1, "30"]] as const) await f.write(row, col, input);
    await f.chart(3, {includeFilteredRows: false, includeHiddenRows: false}, "pie");
    await f.visibility(true);
    expect(f.data()).toEqual({categories: ["A", "C"], categoryIndexes: [0, 2], series: [{values: [10, 30]}]});
    await f.visibility(false);
    // Filter results are derived: create the exact original row-2 exclusion through criteria.
    await f.commit({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}},
      hasHeaders: true, criteria: {0: {type: "oneOf", values: ["A", "C"]}}});
    expect(f.runtime.snapshot().sheet(sheetId).filteredRows).toEqual({2: true});
    expect(f.data()).toEqual({categories: ["A", "C"], categoryIndexes: [0, 2], series: [{values: [10, 30]}]});
  } finally {f.runtime.dispose();}
});
