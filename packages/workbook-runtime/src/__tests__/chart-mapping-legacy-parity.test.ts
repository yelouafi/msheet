import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1";
it("resolves chart data mapping for duplicate, blank, and single-axis ranges", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot(), result = await runtime.execute(command);
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before.document());
    for (const id of ["object-1", "object-2", "object-3"]) expect(runtime.snapshot().chartData(id)).toEqual(before.chartData(id));
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after.document());
    for (const id of ["object-1", "object-2", "object-3"]) expect(runtime.snapshot().chartData(id)).toEqual(after.chartData(id));
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      for (const id of ["object-1", "object-2", "object-3"]) {
        expect(loaded.runtime.snapshot().chartData(id)).toEqual(after.chartData(id));
        expect(loaded.runtime.snapshot().chartSeriesDefinitions(id)).toEqual(after.chartSeriesDefinitions(id));
      }
    } finally {loaded.runtime.dispose();}
  }
  const write = (row: number, col: number, input: string) => commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
  const create = (row: number, col: number, start: {row: number; col: number}, end: {row: number; col: number}, orientation: "columns" | "rows") => commit({kind: "chart.create", definition: {
    sheetId, name: "Chart", zIndex: 1, anchor: {cell: {row, col}, offsetX: 0, offsetY: 0, width: 360, height: 240},
    chart: {source: {kind: "range", sheetId, range: {start, end}, orientation}},
  }});
  const series = (id: string) => runtime.snapshot().chartData(id)!.series.map(series => ({name: series.name, values: series.points.map(point => point.y.numericValue)}));
  try {
    for (const [row, col, input] of [[0, 0, "Month"], [0, 1, "Sales"], [0, 2, "Sales"], [2, 0, "Feb"],
      [1, 1, "10"], [1, 2, "not a number"], [2, 1, "15"], [2, 2, "6"]] as const) await write(row, col, input);
    await create(0, 4, {row: 0, col: 0}, {row: 2, col: 2}, "columns");
    const data = runtime.snapshot().chartData("object-1")!;
    expect(data.categories).toEqual([{index: 0, text: "1", cell: {sheetId, row: 1, col: 0}}, {index: 1, text: "Feb", cell: {sheetId, row: 2, col: 0}}]);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 0})?.value).toBe("Feb");
    expect(series("object-1")).toEqual([{name: "Sales", values: [10, 15]}, {name: "Sales 2", values: [null, 6]}]);
    expect(data.series.map(series => series.points.map(point => point.y.cell))).toEqual([
      [{sheetId, row: 1, col: 1}, {sheetId, row: 2, col: 1}], [{sheetId, row: 1, col: 2}, {sheetId, row: 2, col: 2}],
    ]);
    expect(runtime.snapshot().chartSeriesDefinitions("object-1")).toMatchObject({
      sourceCategorySource: {sheetId, range: {start: {row: 1, col: 0}, end: {row: 2, col: 0}}},
      sourceSeries: [
        {name: "Sales", nameSource: {sheetId, cell: {row: 0, col: 1}}, valuesSource: {sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}}},
        {name: "Sales 2", nameSource: {sheetId, cell: {row: 0, col: 2}}, valuesSource: {sheetId, range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}}},
      ],
    });
    for (const col of [1, 2]) expect(runtime.snapshot().cell(sheetId, {row: 0, col})?.value).toBe("Sales");
    await write(4, 0, "Revenue"); await write(5, 0, "10"); await write(6, 0, "20");
    await create(4, 2, {row: 4, col: 0}, {row: 6, col: 0}, "columns");
    expect(runtime.snapshot().chartData("object-2")!.categories).toEqual([{index: 0, text: "1", cell: null}, {index: 1, text: "2", cell: null}]);
    expect(series("object-2")).toEqual([{name: "Revenue", values: [10, 20]}]);
    expect(runtime.snapshot().chartSeriesDefinitions("object-2")).toMatchObject({sourceSeries: [
      {nameSource: {sheetId, cell: {row: 4, col: 0}}, valuesSource: {sheetId, range: {start: {row: 5, col: 0}, end: {row: 6, col: 0}}}},
    ]});
    expect(runtime.snapshot().chartSeriesDefinitions("object-2")?.sourceCategorySource).toBeUndefined();
    await write(8, 0, "Row Series"); await write(8, 1, "7"); await write(8, 2, "9");
    await create(8, 4, {row: 8, col: 0}, {row: 8, col: 2}, "rows");
    expect(runtime.snapshot().chartData("object-3")!.categories).toEqual([{index: 0, text: "1", cell: null}, {index: 1, text: "2", cell: null}]);
    expect(series("object-3")).toEqual([{name: "Row Series", values: [7, 9]}]);
    expect(runtime.snapshot().object("object-3")?.chart?.source).toMatchObject({orientation: "rows"});
    expect(runtime.snapshot().chartSeriesDefinitions("object-3")).toMatchObject({sourceSeries: [
      {nameSource: {sheetId, cell: {row: 8, col: 0}}, valuesSource: {sheetId, range: {start: {row: 8, col: 1}, end: {row: 8, col: 2}}}},
    ]});
    expect(runtime.snapshot().chartSeriesDefinitions("object-3")?.sourceCategorySource).toBeUndefined();
  } finally {runtime.dispose();}
});
