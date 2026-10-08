import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1", objectId = "object-1";
it("moves chart sheet object anchors through structural edits", async () => {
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
  try {
    await commit({kind: "chart.create", definition: {sheetId, name: "Chart 1", zIndex: 1,
      anchor: {cell: {row: 4, col: 4}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: {}}});
    await commit({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 2, count: 2});
    expect(runtime.snapshot().document().sheetObjects[objectId]?.anchor.cell).toEqual({row: 6, col: 4});
    await commit({kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "delete", index: 1, count: 2});
    expect(runtime.snapshot().document().sheetObjects[objectId]?.anchor.cell).toEqual({row: 6, col: 2});
    await commit({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "delete", index: 6, count: 1});
    expect(runtime.snapshot().document().sheetObjects[objectId]).toBeUndefined();
  } finally {runtime.dispose();}
});

it("moves range-backed chart sources through structural edits", async () => {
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
  try {
    await commit({kind: "chart.create", definition: {sheetId, name: "Chart 1", zIndex: 1,
      anchor: {cell: {row: 0, col: 4}, offsetX: 0, offsetY: 0, width: 360, height: 240}, chart: {
        source: {kind: "range", sheetId, orientation: "columns",
          range: {start: {row: 1, col: 1}, end: {row: 3, col: 2}}},
      }}});
    await commit({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1});
    expect(runtime.snapshot().document().sheetObjects[objectId]?.chart?.source).toMatchObject({
      range: {start: {row: 2, col: 1}, end: {row: 4, col: 2}},
    });
    await commit({kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "delete", index: 1, count: 1});
    expect(runtime.snapshot().document().sheetObjects[objectId]?.chart?.source).toMatchObject({
      range: {start: {row: 2, col: 1}, end: {row: 4, col: 1}},
    });
    await commit({kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "delete", index: 1, count: 1});
    expect(runtime.snapshot().document().sheetObjects[objectId]?.chart?.source).toBeUndefined();
    expect(runtime.snapshot().document().sheetObjects[objectId]?.chart?.categorySource).toBeUndefined();
    expect(runtime.snapshot().chartData(objectId)).toBeNull();
  } finally {runtime.dispose();}
});
