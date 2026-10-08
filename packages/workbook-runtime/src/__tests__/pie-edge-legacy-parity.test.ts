import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", valueSheetId = "sheet-2", objectId = "object-1";
it.each(["vertical", "horizontal"] as const)("resolves source-less explicit Pie data at the %s full-sheet edge", async orientation => {
  const runtime = createWorkbookRuntime({rows: 3, cols: 3}, () => {});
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
    await commit({kind: "sheet.create", name: "Sheet2"});
    const horizontal = orientation === "horizontal";
    for (let index = 0; index < 3; index++) {
      await commit({kind: "cells.write", sheetId, writes: [{row: horizontal ? 2 : index, col: horizontal ? index : 0, input: ["A", "B", "C"][index]}]});
      await commit({kind: "cells.write", sheetId: valueSheetId, writes: [{row: horizontal ? 2 : index, col: horizontal ? index : 2, input: String((index + 1) * 10)}]});
    }
    const categorySource = {sheetId, range: horizontal ? {start: {row: 2, col: 0}, end: {row: 2, col: 2}} : {start: {row: 0, col: 0}, end: {row: 2, col: 0}}};
    const valuesSource = {sheetId: valueSheetId, range: horizontal ? {start: {row: 2, col: 0}, end: {row: 2, col: 2}} : {start: {row: 0, col: 2}, end: {row: 2, col: 2}}};
    await commit({kind: "chart.create", definition: {sheetId, name: "Chart 1", zIndex: 1,
      anchor: {cell: {row: 0, col: 1}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: {
        categorySource, dataOptions: {includeFilteredRows: false, includeHiddenColumns: false, includeHiddenRows: false},
        series: [{name: "Edge", valuesSource}], type: "pie",
      }}});
    expect(runtime.snapshot().object(objectId)?.chart?.source).toBeUndefined();
    const data = runtime.snapshot().chartData(objectId)!;
    expect(data.categories.map(category => category.text)).toEqual(["A", "B", "C"]);
    expect(data.categories.map(category => category.index)).toEqual([0, 1, 2]);
    expect(data.series).toMatchObject([{name: "Edge"}]);
    expect(data.series[0].points.map(point => point.y.numericValue)).toEqual([10, 20, 30]);
    expect(runtime.snapshot().chartSeriesDefinitions(objectId)?.series).toMatchObject([{name: "Edge", valuesSource}]);
    expect(data.series[0].points.map(point => point.y.cell)).toEqual([0, 1, 2].map(index => ({sheetId: valueSheetId, row: horizontal ? 2 : index, col: horizontal ? index : 2})));
    if (!horizontal) {
      // Derived filters replace direct publication of a filtered-row mask.
      await commit({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}},
        hasHeaders: false, criteria: {0: {type: "oneOf", values: ["Absent"]}}});
      expect(runtime.snapshot().sheet(sheetId).filteredRows).toEqual({0: true, 1: true, 2: true});
      const filtered = runtime.snapshot().chartData(objectId)!;
      expect(filtered.categories).toEqual([]);
      expect(filtered.series).toMatchObject([{name: "Edge", points: []}]);
    }
  } finally {runtime.dispose();}
});
