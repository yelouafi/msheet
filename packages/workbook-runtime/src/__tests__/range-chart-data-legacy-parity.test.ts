import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", objectId = "object-1";

it("resolves range-backed chart data from current cells", async () => {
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
    for (const [row, col, input] of [
      [0, 0, "Month"], [0, 1, "Revenue"], [0, 2, "Cost"],
      [1, 0, "Jan"], [1, 1, "10"], [1, 2, "4"],
      [2, 0, "Feb"], [2, 1, "15"], [2, 2, "6"],
    ] as const) await commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    const source = {kind: "range" as const, sheetId,
      range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, orientation: "columns" as const};
    const definition = {sheetId, name: "Chart 1", zIndex: 1,
      anchor: {cell: {row: 0, col: 4}, offsetX: 0, offsetY: 0, width: 360, height: 240},
      chart: {type: "column" as const, source}};
    await commit({kind: "chart.create", definition});
    expect(runtime.snapshot().object(objectId)?.chart?.source).toEqual(source);
    const data = runtime.snapshot().chartData(objectId)!;
    expect(data.categories).toEqual([
      {index: 0, text: "Jan", cell: {sheetId, row: 1, col: 0}},
      {index: 1, text: "Feb", cell: {sheetId, row: 2, col: 0}},
    ]);
    expect(data.series.map(series => ({name: series.name, values: series.points.map(point => point.y.numericValue),
      valueCells: series.points.map(point => point.y.cell)}))).toEqual([
      {name: "Revenue", values: [10, 15], valueCells: [{sheetId, row: 1, col: 1}, {sheetId, row: 2, col: 1}]},
      {name: "Cost", values: [4, 6], valueCells: [{sheetId, row: 1, col: 2}, {sheetId, row: 2, col: 2}]},
    ]);
    // Source vectors replace the legacy combined mapping and label wrappers.
    expect(runtime.snapshot().chartSeriesDefinitions(objectId)).toMatchObject({
      sourceCategorySource: {sheetId, range: {start: {row: 1, col: 0}, end: {row: 2, col: 0}}},
      sourceSeries: [
        {name: "Revenue", nameSource: {sheetId, cell: {row: 0, col: 1}},
          valuesSource: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}}},
        {name: "Cost", nameSource: {sheetId, cell: {row: 0, col: 2}},
          valuesSource: {sheetId, range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}}},
      ],
    });
    await commit({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "24"}]});
    expect(runtime.snapshot().chartData(objectId)?.series[0]?.points.map(point => point.y.numericValue)).toEqual([10, 24]);
    const currentSource = runtime.snapshot().object(objectId)?.chart?.source;
    expect(currentSource?.kind).toBe("range");
    if (currentSource?.kind !== "range") throw Error("Expected range-backed chart source");
    await commit({kind: "chart.update", objectId, definition: {...definition,
      chart: {...definition.chart, source: {...currentSource, orientation: "rows"}}}});
    expect(runtime.snapshot().object(objectId)?.chart?.source).toMatchObject({orientation: "rows"});
    const transposed = runtime.snapshot().chartData(objectId)!;
    expect(transposed.categories.map(category => category.text)).toEqual(["Revenue", "Cost"]);
    expect(transposed.series.map(series => ({name: series.name, values: series.points.map(point => point.y.numericValue)}))).toEqual([
      {name: "Jan", values: [10, 4]}, {name: "Feb", values: [24, 6]},
    ]);
  } finally {runtime.dispose();}
});
