import {expect, it} from "vitest";
import {normalizeChartSpec} from "@msheet/core/charts";
import {normalizeSheetObjectAnchor} from "@msheet/core/sheet-objects";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

it("persists chart sheet objects", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, error => {throw error;});
  let persistedState = runtime.snapshot().document();
  const unsubscribe = runtime.subscribe(commit => {
    persistedState = JSON.parse(JSON.stringify(commit.after.document()));
  });
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot().document();
    const result = await runtime.execute(command);
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot().document();
    expect(persistedState).toEqual(after);
    expect(persistedState).not.toBe(after);
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(persistedState).toEqual(before);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(persistedState).toEqual(after);
  }
  try {
    // Authoring normalization now precedes the strict document command.
    const definition = {
      sheetId: "sheet-1", name: "Persisted Chart", zIndex: 1,
      anchor: normalizeSheetObjectAnchor({cell: {row: 1, col: 1}})!,
      chart: normalizeChartSpec({
        type: "bubble",
        axes: {primaryValue: {maximum: 100, numberFormat: "$#,##0"}},
        dataOptions: {blankCellMode: "connect", includeHiddenRows: false},
        legend: {overlay: true, position: "right"},
        seriesStyles: [{color: "#ABC"}, {color: "not-a-color"}],
        showTitle: false,
        style: {palette: ["#123", "not-a-color"]},
      }),
    };
    await commit({kind: "chart.create", definition});
    const objectId = "object-1";
    const expectedChart = {
      axes: {primaryValue: {maximum: 100, numberFormat: "$#,##0"}},
      dataOptions: {blankCellMode: "connect", includeHiddenRows: false},
      legend: {overlay: true, position: "right"},
      seriesStyles: [{color: "#aabbcc"}],
      showTitle: false,
      style: {palette: ["#112233"]},
    };
    expect(persistedState.sheetObjects[objectId]).toMatchObject({
      id: objectId, kind: "chart", name: "Persisted Chart", chart: expectedChart,
    });
    const seriesStyles = [{color: "#123456"}, {}, {color: "#fedcba"}];
    await commit({kind: "chart.update", objectId, definition: {
      ...definition, chart: normalizeChartSpec({...definition.chart, seriesStyles}),
    }});
    expect(runtime.snapshot().object(objectId)?.chart?.seriesStyles).toEqual(seriesStyles);
    const loaded = loadWorkbookRuntime(persistedState, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(persistedState);
      expect(loaded.runtime.snapshot().object(objectId)).toMatchObject({
        id: objectId, name: "Persisted Chart", chart: {...expectedChart, seriesStyles},
      });
    } finally {loaded.runtime.dispose();}
  } finally {unsubscribe(); runtime.dispose();}
});
