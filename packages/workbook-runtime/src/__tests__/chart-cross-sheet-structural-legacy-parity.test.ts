import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sourceSheetId = "sheet-1", chartSheetId = "sheet-2", objectId = "object-1";
it("moves chart category ranges when their source sheet changes structurally", async () => {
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
    await commit({kind: "sheet.create", name: "Sheet 2"});
    await commit({kind: "chart.create", definition: {sheetId: chartSheetId, name: "Chart 1", zIndex: 1,
      anchor: { cell: { row: 2, col: 2 }, offsetX: 0, offsetY: 0, width: 360, height: 240 },
      chart: {
        categorySource: {
          range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
          sheetId: sourceSheetId,
        },
        series: [{
          nameSource: { cell: { row: 0, col: 4 }, sheetId: sourceSheetId },
          valuesSource: {
            range: { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
            sheetId: sourceSheetId,
          },
        }],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 2 } },
          sheetId: sourceSheetId,
        },
      },
    }});

    await commit({kind: "sheet.spliceAxis", sheetId: sourceSheetId, axis: "row", operation: "insert", index: 0, count: 1});
    expect(runtime.snapshot().document().sheetObjects[objectId]).toMatchObject({
      anchor: { cell: { row: 2, col: 2 } },
      chart: {
        categorySource: {
          range: { start: { row: 2, col: 3 }, end: { row: 3, col: 3 } },
        },
        source: {
          range: { start: { row: 1, col: 0 }, end: { row: 3, col: 2 } },
        },
        series: [{
          nameSource: { cell: { row: 1, col: 4 } },
          valuesSource: {
            range: { start: { row: 2, col: 4 }, end: { row: 3, col: 4 } },
          },
        }],
      },
    });
  } finally {runtime.dispose();}
});

it("moves extended chart series, title, and axis references through structural edits", async () => {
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
    await commit({kind: "sheet.create", name: "Sheet 2"});
    await commit({kind: "chart.create", definition: {sheetId: chartSheetId, name: "Chart 1", zIndex: 1,
      anchor: { cell: { row: 2, col: 2 }, offsetX: 0, offsetY: 0, width: 360, height: 240 },
      chart: {
        type: "bubble",
        axes: {
          primaryValue: {
            title: {
              source: { cell: { row: 0, col: 6 }, sheetId: sourceSheetId },
            },
          },
        },
        series: [{
          bubbleSizeSource: {
            range: { start: { row: 1, col: 5 }, end: { row: 2, col: 5 } },
            sheetId: sourceSheetId,
          },
          nameSource: { cell: { row: 0, col: 4 }, sheetId: sourceSheetId },
          valuesSource: {
            range: { start: { row: 1, col: 4 }, end: { row: 2, col: 4 } },
            sheetId: sourceSheetId,
          },
          xValuesSource: {
            range: { start: { row: 1, col: 3 }, end: { row: 2, col: 3 } },
            sheetId: sourceSheetId,
          },
        }],
        source: {
          kind: "range",
          orientation: "columns",
          range: { start: { row: 0, col: 0 }, end: { row: 2, col: 1 } },
          sheetId: sourceSheetId,
        },
        titleOptions: {
          source: { cell: { row: 0, col: 7 }, sheetId: sourceSheetId },
        },
      },
    }});

    await commit({kind: "sheet.spliceAxis", sheetId: sourceSheetId, axis: "row", operation: "insert", index: 0, count: 1});
    expect(runtime.snapshot().document().sheetObjects[objectId]?.chart).toMatchObject({
      type: "bubble",
      axes: {
        primaryValue: {
          title: { source: { cell: { row: 1, col: 6 } } },
        },
      },
      series: [{
        bubbleSizeSource: {
          range: { start: { row: 2, col: 5 }, end: { row: 3, col: 5 } },
        },
        nameSource: { cell: { row: 1, col: 4 } },
        valuesSource: {
          range: { start: { row: 2, col: 4 }, end: { row: 3, col: 4 } },
        },
        xValuesSource: {
          range: { start: { row: 2, col: 3 }, end: { row: 3, col: 3 } },
        },
      }],
      titleOptions: {
        source: { cell: { row: 1, col: 7 } },
      },
    });
  } finally {runtime.dispose();}
});

it("clears range-backed chart sources when the source sheet is removed", async () => {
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
    await commit({kind: "sheet.create", name: "Sheet 2"});
    await commit({kind: "chart.create", definition: {sheetId: chartSheetId, name: "Chart 1", zIndex: 1,
      anchor: { cell: { row: 0, col: 0 }, offsetX: 0, offsetY: 0, width: 360, height: 240 },
      chart: {
        categorySource: {
          sheetId: sourceSheetId,
          range: {
            start: { row: 1, col: 0 },
            end: { row: 1, col: 0 },
          },
        },
        source: {
          kind: "range",
          sheetId: sourceSheetId,
          range: {
            start: { row: 0, col: 0 },
            end: { row: 1, col: 1 },
          },
          orientation: "columns",
        },
      },
    }});

    await commit({kind: "sheet.delete", sheetId: sourceSheetId});
    expect(runtime.snapshot().document().sheetObjects[objectId]).toMatchObject({
      id: objectId,
      sheetId: chartSheetId,
    });
    expect(runtime.snapshot().document().sheetObjects[objectId]?.chart?.source).toBeUndefined();
    expect(runtime.snapshot().document().sheetObjects[objectId]?.chart?.categorySource).toBeUndefined();
    expect(runtime.snapshot().chartData(objectId)).toBeNull();
  } finally {runtime.dispose();}
});

