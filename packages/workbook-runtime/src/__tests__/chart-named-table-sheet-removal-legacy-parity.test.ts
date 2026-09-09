import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
import {ErrorType} from "@msheet/core/errors";
const sheetId = "sheet-1", chartSheetId = "sheet-2", objectIds = ["object-1", "object-2"];
it("clears table and named-range chart sources when their source sheet is removed", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot(), result = await runtime.execute(command);
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before.document());
    for (const objectId of objectIds) expect(runtime.snapshot().chartData(objectId)).toEqual(before.chartData(objectId));
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after.document());
    for (const objectId of objectIds) expect(runtime.snapshot().chartData(objectId)).toEqual(after.chartData(objectId));
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      for (const objectId of objectIds) expect(loaded.runtime.snapshot().chartData(objectId)).toEqual(after.chartData(objectId));
      for (const objectId of objectIds) expect(loaded.runtime.snapshot().chartSeriesDefinitions(objectId)).toEqual(after.chartSeriesDefinitions(objectId));
    } finally {loaded.runtime.dispose();}
  }
  try {
    await commit({kind: "sheet.create", name: "Sheet 2"});
    for (const [row, col, input] of [[0, 0, "Month"], [0, 1, "Revenue"], [1, 0, "Jan"], [1, 1, "10"]] as const)
      await commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    await commit({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 1}});
    await commit({kind: "name.setRange", name: "ChartData", sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 1}});
    await commit({kind: "chart.create", definition: {sheetId: chartSheetId, name: "Chart 1", zIndex: 1,
      anchor: {cell: {row: 0, col: 0}, offsetX: 0, offsetY: 0, width: 360, height: 240},
      chart: {source: {kind: "table", tableId: "table-1", orientation: "columns"}}}});
    await commit({kind: "chart.create", definition: {sheetId: chartSheetId, name: "Chart 2", zIndex: 2,
      anchor: {cell: {row: 5, col: 0}, offsetX: 0, offsetY: 0, width: 360, height: 240},
      chart: {source: {kind: "namedRange", name: "ChartData", orientation: "columns"}}}});
    await commit({kind: "sheet.delete", sheetId});
    for (const objectId of objectIds) expect(runtime.snapshot().document().sheetObjects[objectId]?.chart?.source).toBeUndefined();
    expect(Object.values(runtime.snapshot().document().namedRanges).find(name => name.name === "ChartData"))
      .toMatchObject({referenceError: ErrorType.REF});
  } finally {runtime.dispose();}
});
