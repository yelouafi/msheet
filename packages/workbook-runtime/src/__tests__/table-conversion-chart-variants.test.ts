import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

it.each(["headerless", "totals", "reordered", "rows", "empty"] as const)("preserves %s table-chart data and exact conversion history", async variant => {
  const runtime = createWorkbookRuntime({rows: 15, cols: 12}, () => {}), sheetId = "sheet-1";
  async function commit(command: WorkbookCommand) {const result = await runtime.execute(command); expect(result).toMatchObject({status: "committed"}); return result;}
  try {
    const rows = variant === "headerless" ? [["Jan", "10", "2"], ["Feb", "20", "4"]]
      : variant === "empty" ? [["Month", "Amount", "Size"]] : [["Month", "Amount", "Size"], ["Jan", "10", "2"], ["Feb", "20", "4"]];
    await commit({kind: "cells.write", sheetId, writes: rows.flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    await commit({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: rows.length - 1, col: 2}, hasHeaders: variant !== "headerless"});
    if (variant === "totals") {
      await commit({kind: "table.setTotalsVisible", tableId: "table-1", visible: true});
      await commit({kind: "cells.write", sheetId, writes: [{row: 3, col: 0, input: "Total"}, {row: 3, col: 1, input: "30"}, {row: 3, col: 2, input: "6"}]});
    }
    const table = runtime.snapshot().tables["table-1"];
    await commit({kind: "chart.create", definition: {sheetId, name: "Chart", zIndex: 0,
      anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
      chart: {type: "column", source: {kind: "table", tableId: table.id, orientation: variant === "rows" ? "rows" : "columns",
        ...(variant === "totals" ? {includeTotals: true} : {}),
        ...(variant === "reordered" ? {columnIds: [table.columns[0].id, table.columns[2].id, table.columns[1].id, table.columns[1].id]} : {})}}}});
    const before = runtime.snapshot(), data = before.chartData("object-1");
    if (variant === "empty") expect(data).toBeNull();
    else expect(data?.series.length).toBeGreaterThan(0);
    const converted = await commit({kind: "table.convertToRange", tableId: table.id, hiddenHeaderPolicy: "reveal"});
    if (converted.status !== "committed") throw Error("Expected conversion");
    const after = runtime.snapshot().document();
    const expected = data ? {...data, series: data.series.map(({sourceIndex: _index, ...series}) => series)} : null;
    expect(runtime.snapshot().chartData("object-1")).toEqual(expected);
    const loaded = loadWorkbookRuntime(after, {}, () => {});
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {expect(loaded.runtime.snapshot().document()).toEqual(after); expect(loaded.runtime.snapshot().chartData("object-1")).toEqual(expected);}
    finally {loaded.runtime.dispose();}
    await runtime.restore(converted.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(converted.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});

it.each(["series", "column"] as const)("guards unresolved table-chart %s references without partial changes", async kind => {
  const runtime = createWorkbookRuntime({rows: 15, cols: 12}, () => {}), sheetId = "sheet-1";
  try {
    expect(await runtime.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}})).toMatchObject({status: "committed"});
    const beforeCreate = runtime.snapshot();
    const created = await runtime.execute({kind: "chart.create", definition: {sheetId, name: "Broken", zIndex: 0,
      anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200},
      chart: {source: {kind: "table", tableId: "table-1", orientation: "columns", ...(kind === "column" ? {columnIds: ["missing"]} : {})},
        ...(kind === "series" ? {series: [{sourceLine: {sheetId, range: {start: {row: 1, col: 9}, end: {row: 2, col: 9}}}}]} : {})}}});
    if (kind === "column") {
      expect(created).toMatchObject({status: "rejected"});
      expect(runtime.snapshot()).toBe(beforeCreate);
      expect(await runtime.execute({kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"})).toMatchObject({status: "committed"});
      return;
    }
    expect(created).toMatchObject({status: "committed"});
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "table.convertToRange", tableId: "table-1", hiddenHeaderPolicy: "reveal"})).toMatchObject({status: "rejected", code: "invalidTableConversion"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
