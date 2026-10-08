import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

it("does not truncate explicit category vectors to inferred source header geometry", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {}), sheetId = "sheet-1";
  async function commit(command: WorkbookCommand) {expect(await runtime.execute(command)).toMatchObject({status: "committed"});}
  try {
    await commit({kind: "cells.write", sheetId, writes: [["Jan", "10"], ["Feb", "20"]]
      .flatMap((row, r) => row.map((input, col) => ({row: r + 1, col, input})))});
    await commit({kind: "chart.create", definition: {sheetId, name: "Explicit categories", zIndex: 0,
      anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
      chart: {type: "column", source: {kind: "range", sheetId, orientation: "columns", range: {start: {row: 1, col: 0}, end: {row: 2, col: 1}}},
        categorySource: {sheetId, range: {start: {row: 1, col: 0}, end: {row: 2, col: 0}}},
        series: [{name: "Amount", valuesSource: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}}}]}}});
    const data = runtime.snapshot().chartData("object-1");
    expect(data?.categories.map(category => category.text)).toEqual(["Jan", "Feb"]);
    expect(data?.series[0].points.map(point => point.y.numericValue)).toEqual([10, 20]);
    const loaded = loadWorkbookRuntime(runtime.snapshot().document(), {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().chartData("object-1")).toEqual(data);}
    finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
