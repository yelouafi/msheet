import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type ChartDefinition} from "../index";
const sheetId = "sheet-1", objectId = "object-1";
it("keeps multiple series aligned with categories when an offset row is hidden", async () => {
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
  const visibility = (hidden: boolean) => commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 6, hidden}]});
  const data = () => {
    const data = runtime.snapshot().chartData(objectId)!;
    return {categories: data.categories.map(category => category.text), series: data.series.map(series => ({name: series.name,
      values: series.points.map(point => point.y.numericValue), valueCells: series.points.map(point => point.y.cell)}))};
  };
  try {
    for (const [row, col, input] of [[0, 0, "Month"], [0, 1, "Actual"], [1, 0, "Jan"], [1, 1, "10"],
      [2, 0, "Feb"], [2, 1, "15"], [3, 0, "Mar"], [3, 1, "20"],
      [4, 3, "Forecast"], [5, 3, "12"], [6, 3, "18"], [7, 3, "25"]] as const)
      await commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    const definition: ChartDefinition = {sheetId, name: "Chart 1", zIndex: 1,
      anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: {
        dataOptions: {includeHiddenRows: false}, series: [{sourceLine: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 3, col: 1}}}},
          {nameSource: {cell: {row: 4, col: 3}, sheetId}, valuesSource: {range: {start: {row: 5, col: 3}, end: {row: 7, col: 3}}, sheetId}}],
        source: {kind: "range", orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, sheetId},
      }};
    await commit({kind: "chart.create", definition});
    await visibility(true);
    expect(data()).toEqual({categories: ["Jan", "Mar"], series: [
      {name: "Actual", values: [10, 20], valueCells: [{sheetId, row: 1, col: 1}, {sheetId, row: 3, col: 1}]},
      {name: "Forecast", values: [12, 25], valueCells: [{sheetId, row: 5, col: 3}, {sheetId, row: 7, col: 3}]},
    ]});
    await visibility(false);
    await commit({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 4, col: 3}, end: {row: 7, col: 3}},
      hasHeaders: true, criteria: {3: {type: "oneOf", values: ["12", "25"]}}});
    await commit({kind: "chart.update", objectId, definition: {...definition, chart: {...definition.chart,
      dataOptions: {includeFilteredRows: false, includeHiddenRows: false}}}});
    expect(data()).toMatchObject({categories: ["Jan", "Mar"], series: [{values: [10, 20]}, {values: [12, 25]}]});
  } finally {runtime.dispose();}
});
