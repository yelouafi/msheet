import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type ChartDefinition} from "../index";
const sheetId = "sheet-1", objectId = "object-1";
const range = (r1: number, c1: number, r2: number, c2: number) => ({sheetId, range: {start: {row: r1, col: c1}, end: {row: r2, col: c2}}});
const definition = (chart: ChartDefinition["chart"]): ChartDefinition => ({sheetId, name: "Bubble", zIndex: 0,
  anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart});
function fixture() {
  const runtime = createWorkbookRuntime({rows: 30, cols: 12}, () => {});
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot(), result = await runtime.execute(command);
    expect(result.status, JSON.stringify(result)).toBe("committed");
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after.document());
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after.document());
      expect(loaded.runtime.snapshot().chartSeriesDefinitions(objectId)).toEqual(after.chartSeriesDefinitions(objectId));
      expect(loaded.runtime.snapshot().chartData(objectId)).toEqual(after.chartData(objectId));
    } finally {loaded.runtime.dispose();}
  }
  return {runtime, commit};
}

const explicit = (id: string, name: string) => ({name,
  xValuesSource: {...range(0, 0, 2, 0), sheetId: id}, valuesSource: {...range(0, 1, 2, 1), sheetId: id}, bubbleSizeSource: {...range(0, 2, 2, 2), sheetId: id}});
const cells = [[0, 0, "1"], [1, 0, "2"], [2, 0, "3"], [0, 1, "10"], [1, 1, "20"], [2, 1, "30"],
  [0, 2, "100"], [1, 2, "200"], [2, 2, "300"]] as const;

it("retains the presentation identity of an explicit series after an earlier one is hidden", async () => {
  const {runtime, commit} = fixture(), firstId = "sheet-2", secondId = "sheet-3";
  try {
    await commit({kind: "sheet.create", name: "Sheet2"});
    await commit({kind: "sheet.create", name: "Sheet3"});
    const sourceCells = [["Label", "X", "Y", "Size"], ["A", "1", "10", "100"], ["B", "2", "20", "200"]];
    for (let row = 0; row < 3; row++) for (let col = 0; col < 4; col++)
      await commit({kind: "cells.edit", sheetId, row, col, input: sourceCells[row][col]});
    for (const id of [firstId, secondId]) for (const [row, col, input] of cells)
      await commit({kind: "cells.edit", sheetId: id, row, col, input});
    await commit({kind: "chart.create", definition: definition({type: "bubble", dataOptions: {includeHiddenRows: false},
      source: {kind: "range", orientation: "columns", ...range(0, 0, 2, 3)},
      series: [
        {...explicit(firstId, "Hidden"), sourceIndex: 1, style: {fill: {color: "#111111"}, line: {color: "#222222", width: 2}, marker: {shape: "square", size: 6}}},
        {...explicit(secondId, "Visible"), sourceIndex: 1, style: {fill: {color: "#333333"}, line: {color: "#444444", width: 4}, marker: {shape: "diamond", size: 10}}},
      ]})});
    for (const index of [0, 1, 2]) await commit({kind: "sheet.setAxisVisibility", sheetId: firstId, axis: "row", writes: [{index, hidden: true}]});
    const series = runtime.snapshot().chartData(objectId)!.series;
    expect(series).toHaveLength(1);
    expect(series[0]).toMatchObject({name: "Visible", presentationIndex: 1, sourceIndex: 1});
    expect(series[0].points.map(point => point.y.numericValue)).toEqual([10, 20, 30]);
  } finally {runtime.dispose();}
});

it("distinguishes varying-axis point exclusion from fixed-axis role exclusion", async () => {
  const {runtime, commit} = fixture();
  try {
    for (const [row, col, input] of cells) await commit({kind: "cells.edit", sheetId, row: col, col: row, input});
    await commit({kind: "chart.create", definition: definition({type: "bubble", dataOptions: {includeHiddenColumns: false, includeHiddenRows: false},
      series: [{xValuesSource: range(0, 0, 0, 2), valuesSource: range(1, 0, 1, 2), bubbleSizeSource: range(2, 0, 2, 2)}]})});
    await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 1, hidden: true}]});
    const points = runtime.snapshot().chartData(objectId)!.series[0].points;
    expect(points.map(point => point.x?.numericValue)).toEqual([1, 3]);
    expect(points.map(point => point.y.numericValue)).toEqual([10, 30]);
    expect(points.map(point => point.bubbleSize?.numericValue)).toEqual([100, 300]);
    await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 1, hidden: false}]});
    await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 0, hidden: true}]});
    expect(runtime.snapshot().chartData(objectId)?.series).toEqual([]);
  } finally {runtime.dispose();}
});
