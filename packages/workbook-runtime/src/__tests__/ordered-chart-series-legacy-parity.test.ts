import {expect, it} from "vitest";
import {normalizeChartSpec} from "@msheet/core/charts";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", objectId = "object-1";
it("applies ordered series descriptors and live category ranges", async () => {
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
  const write = (row: number, col: number, input: string) => commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
  const series = () => runtime.snapshot().chartData(objectId)!.series.map(series => ({name: series.name, color: series.color,
    sourceIndex: series.sourceIndex, values: series.points.map(point => point.y.numericValue)}));
  try {
    for (const [row, col, input] of [[0, 0, "Month"], [0, 1, "Revenue"], [0, 2, "Cost"],
      [1, 0, "Jan"], [1, 1, "10"], [1, 2, "4"], [2, 0, "Feb"], [2, 1, "15"], [2, 2, "6"],
      [1, 3, "North"], [2, 3, "South"], [0, 4, "Forecast"], [1, 4, "12"], [2, 4, "18"]] as const) await write(row, col, input);
    await commit({kind: "chart.create", definition: {sheetId, name: "Chart 1", zIndex: 1,
      anchor: {cell: {row: 0, col: 4}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: normalizeChartSpec({
        categorySource: {range: {start: {row: 1, col: 3}, end: {row: 2, col: 3}}, sheetId},
        series: [{color: "#EA4335", name: "Expenses", sourceLine: {sheetId, range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}}}, {color: "#4285F4", name: "Sales", sourceLine: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}}},
          {color: "#7E57C2", nameSource: {cell: {row: 0, col: 4}, sheetId}, valuesSource: {range: {start: {row: 1, col: 4}, end: {row: 2, col: 4}}, sheetId}}],
        source: {kind: "range", orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, sheetId},
      })}});
    expect(runtime.snapshot().chartData(objectId)!.categories.map(category => category.text)).toEqual(["North", "South"]);
    expect(series()).toMatchObject([
      {color: "#ea4335", name: "Expenses", sourceIndex: 1, values: [4, 6]},
      {color: "#4285f4", name: "Sales", sourceIndex: 0, values: [10, 15]},
      {color: "#7e57c2", name: "Forecast", values: [12, 18]},
    ]);
    await write(2, 3, "West"); await write(0, 4, "Plan"); await write(2, 4, "20");
    expect(runtime.snapshot().chartData(objectId)!.categories.map(category => category.text)).toEqual(["North", "West"]);
    expect(series()[2]).toMatchObject({name: "Plan", values: [12, 20]});
  } finally {runtime.dispose();}
});
