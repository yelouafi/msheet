import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

async function verify(mode: "anchor" | "table" | "column", axis: "row" | "column") {
  const runtime = createWorkbookRuntime({rows: 8, cols: 8}, () => {}), sheetId = "sheet-1", chartSheetId = mode === "table" ? "sheet-2" : sheetId;
  const commit = async (command: WorkbookCommand) => {
    const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed"); return result;
  };
  const anchor = (row: number, col: number) => ({cell: {row, col}, offsetX: 0, offsetY: 0, width: 360, height: 240});
  try {
    if (mode === "table") await commit({kind: "sheet.create", name: "Sheet2"});
    let ids: string[] = [];
    if (mode === "anchor") await commit({kind: "chart.create", definition: {sheetId, name: "Chart 1", zIndex: 0, anchor: anchor(1, 1), chart: {
      type: "column", source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, orientation: "columns"}}}});
    else {
      const matrix = mode === "column" ? [["Category", "Region", "Value"], ["A", "North", "10"]] : [["Category", "Value"], ["A", "10"]];
      await commit({kind: "cells.write", sheetId, writes: matrix.flatMap((row, r) => row.map((input, c) => ({row: r + 1, col: c + 1, input})))});
      await commit({kind: "table.create", sheetId, name: "Table1", start: {row: 1, col: 1}, end: {row: 2, col: matrix[0].length}});
      ids = runtime.snapshot().tables["table-1"].columns.map(column => column.id);
      await commit({kind: "chart.create", definition: {sheetId: chartSheetId, name: "Chart 1", zIndex: 0, anchor: mode === "table" ? anchor(0, 0) : anchor(0, 5), chart: {
        type: "column", source: {kind: "table", tableId: "table-1", columnIds: ids, orientation: "columns"}}}});
      expect(runtime.snapshot().chartData("object-1")).not.toBeNull();
      if (mode === "column") await commit({kind: "chart.create", definition: {sheetId, name: "Chart 2", zIndex: 1, anchor: anchor(3, 5), chart: {
        type: "column", source: {kind: "table", tableId: "table-1", columnIds: [ids[1]], orientation: "columns"}}}});
    }
    const before = runtime.snapshot(), original = before.document(), listener = vi.fn(), unsubscribe = runtime.subscribe(listener);
    const result = await commit({kind: "range.shiftCells", sheetId, operation: "delete", axis,
      range: mode === "anchor" ? {start: {row: 1, col: 1}, end: {row: 1, col: 1}} : mode === "table" ? {start: {row: 1, col: 1}, end: {row: 2, col: 2}}
        : {start: {row: 1, col: 2}, end: {row: 2, col: 2}}});
    unsubscribe(); if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot(), deleted = after.document();
    const inspect = (snapshot: typeof after) => {
      if (mode === "anchor") {expect(snapshot.object("object-1")).toBeUndefined(); expect(snapshot.chartData("object-1")).toBeNull();}
      else if (mode === "table") {
        expect(snapshot.tables["table-1"]).toBeUndefined(); expect(snapshot.object("object-1")).toBeDefined();
        expect(snapshot.object("object-1")?.chart?.source).toBeUndefined(); expect(snapshot.chartData("object-1")).toBeNull();
      } else {
        expect(snapshot.tables["table-1"].columns.map(column => column.id)).toEqual([ids[0], ids[2]]);
        expect(snapshot.object("object-1")?.chart?.source).toEqual({kind: "table", tableId: "table-1", columnIds: [ids[0], ids[2]], orientation: "columns"});
        const data = snapshot.chartData("object-1")!;
        expect(data.categories.map(category => category.text)).toEqual(["A"]);
        expect(data.series.map(series => ({name: series.name, values: series.points.map(point => point.y.numericValue)}))).toEqual([{name: "Value", values: [10]}]);
        expect(snapshot.object("object-2")).toBeDefined(); expect(snapshot.object("object-2")?.chart?.source).toBeUndefined(); expect(snapshot.chartData("object-2")).toBeNull();
      }
    };
    inspect(after); expect(listener).toHaveBeenCalledTimes(1); expect(after.revision).toBe(before.revision + 1);
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(original);
    expect(runtime.snapshot().chartData("object-1")).toEqual(before.chartData("object-1"));
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(deleted); inspect(runtime.snapshot());
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(deleted)), {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(deleted); inspect(loaded.runtime.snapshot());
      if (mode === "column") {
        expect((await loaded.runtime.execute({kind: "table.resizeColumns", tableId: "table-1", columns: 3, totalsContentPolicy: "reject"})).status).toBe("committed");
        expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 3, input: "Region"}, {row: 2, col: 3, input: "North"}]})).status).toBe("committed");
        expect(loaded.runtime.snapshot().object("object-2")?.chart?.source).toBeUndefined();
        expect(loaded.runtime.snapshot().chartData("object-2")).toBeNull();
        expect(loaded.runtime.snapshot().chartData("object-1")).toEqual(after.chartData("object-1"));
      }
    } finally {loaded.runtime.dispose();}
    expect(before.document()).toEqual(original); expect(after.document()).toEqual(deleted);
  } finally {runtime.dispose();}
}
it.each(["row", "column"] as const)("removes a chart anchored in a deleted cell despite partial source references on %s", async axis => {await verify("anchor", axis);});
it.each(["row", "column"] as const)("detaches the surviving chart when its complete source table is deleted on %s", async axis => {await verify("table", axis);});
it("reconciles surviving chart column identities and detaches a chart with no remaining columns", async () => {await verify("column", "column");});
