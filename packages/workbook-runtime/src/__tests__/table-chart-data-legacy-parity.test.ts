import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type ChartDefinition} from "../index";
const sheetId = "sheet-1";
it("resolves table-backed chart sources by stable table and column ids", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot(), result = await runtime.execute(command);
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before.document());
    for (const id of ["object-1", "object-2"]) expect(runtime.snapshot().chartData(id)).toEqual(before.chartData(id));
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after.document());
    for (const id of ["object-1", "object-2"]) expect(runtime.snapshot().chartData(id)).toEqual(after.chartData(id));
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      for (const id of ["object-1", "object-2"]) {
        expect(loaded.runtime.snapshot().chartData(id)).toEqual(after.chartData(id));
        expect(loaded.runtime.snapshot().chartSeriesDefinitions(id)).toEqual(after.chartSeriesDefinitions(id));
      }
    } finally {loaded.runtime.dispose();}
  }
  const write = (row: number, col: number, input: string) => commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
  const definition = (row: number, col: number, source: NonNullable<ChartDefinition["chart"]>["source"]): ChartDefinition => ({
    sheetId, name: "Chart", zIndex: 1, anchor: {cell: {row, col}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: {source},
  });
  const data = (id: string) => {
    const resolved = runtime.snapshot().chartData(id)!;
    return {categories: resolved.categories.map(category => category.text),
      series: resolved.series.map(series => ({name: series.name, values: series.points.map(point => point.y.numericValue)}))};
  };
  try {
    for (const [row, col, input] of [
      [0, 0, "Month"], [0, 1, "Region"], [0, 2, "Revenue"],
      [1, 0, "Jan"], [1, 1, "North"], [1, 2, "10"],
      [2, 0, "Feb"], [2, 1, "South"], [2, 2, "15"],
    ] as const) await write(row, col, input);
    await commit({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 2}});
    const table = runtime.snapshot().document().tables["table-1"];
    const source = {kind: "table" as const, tableId: table.id, columnIds: [table.columns[0].id, table.columns[2].id], orientation: "columns" as const};
    await commit({kind: "chart.create", definition: definition(0, 5, source)});
    expect(data("object-1")).toEqual({categories: ["Jan", "Feb"], series: [{name: "Revenue", values: [10, 15]}]});
    expect(runtime.snapshot().chartData("object-1")?.series.map(series => series.points.map(point => point.y.cell))).toEqual([
      [{sheetId, row: 1, col: 2}, {sheetId, row: 2, col: 2}],
    ]);
    expect(runtime.snapshot().object("object-1")?.chart?.source).toEqual(source);
    await commit({kind: "table.spliceRows", tableId: table.id, operation: "insert", index: 2, count: 1});
    await write(3, 0, "Mar"); await write(3, 2, "22");
    expect(data("object-1")).toEqual({categories: ["Jan", "Feb", "Mar"], series: [{name: "Revenue", values: [10, 15, 22]}]});
    await commit({kind: "table.rename", tableId: table.id, name: "RenamedSales"});
    expect(data("object-1").series[0].values).toEqual([10, 15, 22]);
    expect(runtime.snapshot().object("object-1")?.chart?.source).toEqual(source);
    await write(6, 0, "Apr"); await write(6, 1, "30"); await write(7, 0, "May"); await write(7, 1, "35");
    await commit({kind: "table.create", sheetId, start: {row: 6, col: 0}, end: {row: 7, col: 1}, hasHeaders: false});
    const headerlessTable = runtime.snapshot().document().tables["table-2"];
    await commit({kind: "chart.create", definition: definition(6, 4, {kind: "table", tableId: headerlessTable.id, orientation: "columns"})});
    expect(data("object-2")).toEqual({categories: ["Apr", "May"], series: [{name: "Series B", values: [30, 35]}]});
    // Absence of a header-cell source replaces the old hasSeriesLabels flag.
    expect(runtime.snapshot().chartSeriesDefinitions("object-2")?.sourceSeries?.[0].nameSource).toBeUndefined();
    expect(headerlessTable.hasHeaders).toBe(false);
  } finally {runtime.dispose();}
});
