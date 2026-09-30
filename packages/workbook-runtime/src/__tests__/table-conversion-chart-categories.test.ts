import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

it.each(["column", "scatter", "bubble"] as const)("retains table-inherited categories for explicit %s series on conversion", async type => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 12}, () => {}), sheetId = "sheet-1";
  const commit = async (command: WorkbookCommand) => {const result = await runtime.execute(command); expect(result, JSON.stringify(result)).toMatchObject({status: "committed"}); return result;};
  try {
    await commit({kind: "cells.write", sheetId, writes: [["Month", "Amount", "Size"], ["Jan", "10", "2"], ["Feb", "20", "4"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    await commit({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 2}});
    const valuesSource = {sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}};
    const sizeSource = {sheetId, range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}};
    await commit({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 0,
      anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart: {
        type, source: {kind: "table", tableId: "table-1", orientation: "columns"},
        series: [{name: "Amount", valuesSource, ...(type === "column" ? {} : {xValuesSource: sizeSource}), ...(type === "bubble" ? {bubbleSizeSource: sizeSource} : {})}],
      }}});
    const before = runtime.snapshot(), data = before.chartData("object-1");
    expect(data?.categories.map(category => category.text)).toEqual(["Jan", "Feb"]);
    const result = await commit({kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"});
    if (result.status !== "committed") throw Error("Expected conversion");
    const converted = runtime.snapshot().document();
    expect(runtime.snapshot().chartData("object-1")).toEqual(data);
    const loaded = loadWorkbookRuntime(converted, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(converted);
      expect(loaded.runtime.snapshot().chartData("object-1")).toEqual(data);
    } finally {loaded.runtime.dispose();}
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(converted);
    await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "March"}]});
    expect(runtime.snapshot().chartData("object-1")?.categories.map(category => category.text)).toEqual(["March", "Feb"]);
  } finally {runtime.dispose();}
});
