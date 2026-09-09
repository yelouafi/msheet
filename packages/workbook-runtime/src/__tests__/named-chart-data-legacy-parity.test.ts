import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type ChartDefinition} from "../index";
const sheetId = "sheet-1", objectId = "object-1";
function fixture() {
  let runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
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
  return {
    get runtime() {return runtime;}, commit,
    write: (row: number, col: number, input: string) => commit({kind: "cells.write", sheetId, writes: [{row, col, input}]}),
    chart: (row: number, col: number, source: NonNullable<ChartDefinition["chart"]>["source"]) => commit({kind: "chart.create", definition: {
      sheetId, name: "Chart 1", zIndex: 1, anchor: {cell: {row, col}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: {source},
    }}),
    reload() {
      const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {}, () => {});
      expect(loaded.status).toBe("loaded");
      if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
      runtime.dispose(); runtime = loaded.runtime;
    },
    data() {
      const data = runtime.snapshot().chartData(objectId)!;
      return {categories: data.categories.map(category => category.text),
        series: data.series.map(series => ({name: series.name, values: series.points.map(point => point.y.numericValue)}))};
    },
  };
}
it("retains explicit chart name scope across legacy document loading and name edits", async () => {
  const f = fixture(), scope = {kind: "worksheet" as const, sheetId};
  try {
    for (const [row, col, input] of [[0, 0, "Global"], [1, 0, "4"], [0, 2, "Local"], [1, 2, "9"]] as const) await f.write(row, col, input);
    await f.commit({kind: "name.setRange", name: "Data", sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 0}});
    await f.commit({kind: "name.setRange", name: "Data", sheetId, start: {row: 0, col: 2}, end: {row: 1, col: 2}, scope});
    await f.chart(3, 3, {kind: "namedRange", name: "Data", scope: {kind: "workbook"}, orientation: "columns"});
    f.reload();
    expect(f.data().series[0].values).toEqual([4]);
    await f.commit({kind: "name.rename", name: "Data", newName: "LocalData", scope});
    expect(f.data().series[0].values).toEqual([4]);
    await f.commit({kind: "name.rename", name: "Data", newName: "GlobalData"});
    expect(f.data().series[0].values).toEqual([4]);
  } finally {f.runtime.dispose();}
});
it("resolves named-range chart sources through edits and redefinition", async () => {
  const f = fixture();
  try {
    for (const [row, col, input] of [[0, 0, "Month"], [0, 1, "Revenue"], [1, 0, "Jan"], [1, 1, "10"],
      [2, 0, "Feb"], [2, 1, "15"], [5, 0, "Quarter"], [5, 1, "Forecast"], [6, 0, "Q1"], [6, 1, "40"]] as const) await f.write(row, col, input);
    await f.commit({kind: "name.setRange", name: "ChartData", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}});
    await f.chart(0, 4, {kind: "namedRange", name: "chartdata", orientation: "columns"});
    expect(f.data()).toEqual({categories: ["Jan", "Feb"], series: [{name: "Revenue", values: [10, 15]}]});
    await f.commit({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1});
    expect(f.runtime.snapshot().staticNamedReference(sheetId, "ChartData")).toEqual({status: "resolved", areas: [
      {sheetId, range: {start: {row: 1, col: 0}, end: {row: 3, col: 1}}},
    ]});
    expect(f.data().series[0].values).toEqual([10, 15]);
    await f.commit({kind: "name.setRange", name: "ChartData", sheetId, start: {row: 6, col: 0}, end: {row: 7, col: 1}});
    expect(f.data()).toEqual({categories: ["Q1"], series: [{name: "Forecast", values: [40]}]});
  } finally {f.runtime.dispose();}
});
