import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type ChartDefinition} from "../index";
const sheetId = "sheet-1", objectId = "object-1";
it("keeps offset explicit Bubble ranges aligned when hidden or filtered rows are omitted", async () => {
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
  const visibility = (row: number, hidden: boolean) => commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: row, hidden}]});
  const reference = (row: number, col: number) => ({sheetId, range: {start: {row, col}, end: {row: row + 2, col}}});
  const assertPoints = (indexes: readonly number[]) => {
    const data = runtime.snapshot().chartData(objectId)!;
    expect(data.categories.map(category => category.text)).toEqual(indexes.map(index => ["BP", "AWB", "Deel"][index]));
    expect(data.series).toHaveLength(1);
    const points = data.series[0].points;
    expect(points.map(point => point.index)).toEqual(indexes);
    expect(points.map(point => point.y.numericValue)).toEqual(indexes.map(index => [100, 200, 300][index]));
    expect(points.map(point => point.x?.numericValue)).toEqual(indexes.map(index => [10, 20, 30][index]));
    expect(points.map(point => point.bubbleSize?.numericValue)).toEqual(indexes.map(index => [0.25, 0.5, 0.75][index]));
    expect(points.map(point => point.y.cell)).toEqual(indexes.map(index => ({sheetId, row: index + 1, col: 4})));
    expect(points.map(point => point.x?.cell)).toEqual(indexes.map(index => ({sheetId, row: index + 5, col: 3})));
    expect(points.map(point => point.bubbleSize?.cell)).toEqual(indexes.map(index => ({sheetId, row: index + 9, col: 5})));
  };
  try {
    for (const [row, col, input] of [
      [0, 0, "Bank"], [0, 1, "Base"], [0, 4, "Y"], [1, 0, "BP"], [1, 1, "1"], [1, 4, "100"],
      [2, 0, "AWB"], [2, 1, "2"], [2, 4, "200"], [3, 0, "Deel"], [3, 1, "3"], [3, 4, "300"],
      [4, 3, "X"], [5, 3, "10"], [6, 3, "20"], [7, 3, "30"],
      [8, 5, "Size"], [9, 5, "0.25"], [10, 5, "0.5"], [11, 5, "0.75"],
    ] as const) await commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    const definition: ChartDefinition = {sheetId, name: "Chart 1", zIndex: 1,
      anchor: {cell: {row: 0, col: 7}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: {
        categorySource: reference(1, 0), dataOptions: {includeHiddenRows: false},
        series: [{bubbleSizeSource: reference(9, 5), valuesSource: reference(1, 4), xValuesSource: reference(5, 3)}],
        source: {kind: "range", orientation: "columns", range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, sheetId}, type: "bubble",
      }};
    await commit({kind: "chart.create", definition});
    await visibility(2, true); assertPoints([0, 2]);
    await visibility(2, false);
    await commit({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 3, col: 5}},
      hasHeaders: true, criteria: {0: {type: "oneOf", values: ["BP", "Deel"]}}});
    await commit({kind: "chart.update", objectId, definition: {...definition, chart: {...definition.chart, dataOptions: {includeFilteredRows: false}}}});
    assertPoints([0, 2]);
    await commit({kind: "filter.remove", target: {kind: "range", sheetId}});
    await commit({kind: "chart.update", objectId, definition: {...definition, chart: {...definition.chart,
      dataOptions: {includeFilteredRows: false, includeHiddenRows: false}}}});
    await visibility(6, true); await visibility(11, true); assertPoints([0]);
  } finally {runtime.dispose();}
});
