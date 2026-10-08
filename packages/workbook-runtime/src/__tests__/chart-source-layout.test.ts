import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1";
it.each(["columns", "rows"] as const)("retains Bubble source layout across Pie, split membership and reload in %s orientation", async (orientation) => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  const matrix = [["1", "10", "100"], ["2", "20", "200"], ["3", "30", "300"]];
  const cells = orientation === "columns" ? matrix : matrix[0].map((_, col) => matrix.map(row => row[col]));
  await runtime.execute({kind: "cells.write", sheetId, writes: cells.flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
  const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
  const areas = orientation === "columns" ? [range(0, 0, 0, 2), range(2, 0, 2, 2)] : [range(0, 0, 2, 0), range(0, 2, 2, 2)];
  const definition = {sheetId, name: "Chart", zIndex: 0, anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
    chart: {type: "pie" as const, source: {kind: "range" as const, sheetId, orientation, areas, layout: "bubble" as const}, series: [{sourceIndex: 1}, {sourceIndex: 0}, {sourceIndex: 2}]}};
  expect((await runtime.execute({kind: "chart.create", definition})).status).toBe("committed");
  const data = runtime.snapshot().chartData("object-1")!;
  expect(data.series[0].points.map(point => point.y.numericValue)).toEqual([10, 30]);
  expect(data.categories.map(category => category.text)).toEqual(["1", "2"]);
  expect(runtime.snapshot().chartSeriesDefinitions("object-1")?.sourceSeries).toHaveLength(3);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {}, () => {});
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  expect(loaded.runtime.snapshot().chartData("object-1")).toEqual(data);
  const before = runtime.snapshot();
  expect((await runtime.execute({kind: "chart.update", objectId: "object-1", definition: {...definition, chart: {...definition.chart,
    source: {...definition.chart.source, layout: "unknown" as "bubble"}}}})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
});
