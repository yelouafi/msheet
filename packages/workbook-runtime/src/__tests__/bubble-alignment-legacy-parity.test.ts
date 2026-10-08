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
      for (const id of [objectId, "object-2"]) {
        expect(loaded.runtime.snapshot().chartSeriesDefinitions(id)).toEqual(after.chartSeriesDefinitions(id));
        expect(loaded.runtime.snapshot().chartData(id)).toEqual(after.chartData(id));
      }
    } finally {loaded.runtime.dispose();}
  }
  return {runtime, commit};
}

const explicit = (id: string, name: string) => ({name,
  xValuesSource: {...range(0, 0, 2, 0), sheetId: id}, valuesSource: {...range(0, 1, 2, 1), sheetId: id}, bubbleSizeSource: {...range(0, 2, 2, 2), sheetId: id}});
const cells = [[0, 0, "1"], [1, 0, "2"], [2, 0, "3"], [0, 1, "10"], [1, 1, "20"], [2, 1, "30"],
  [0, 2, "100"], [1, 2, "200"], [2, 2, "300"]] as const;

it("infers equivalent Bubble roles from row and column layouts under transpose", async () => {
  const {runtime, commit} = fixture(), secondId = "sheet-2";
  try {
    await commit({kind: "sheet.create", name: "Sheet2"});
    const columnCells = [["Label", "X", "Y", "Size"], ["A", "1", "10", "100"], ["B", "2", "20", "200"]];
    for (let row = 0; row < 3; row++) for (let col = 0; col < 4; col++) {
      await commit({kind: "cells.edit", sheetId, row, col, input: columnCells[row][col]});
      await commit({kind: "cells.edit", sheetId: secondId, row: col, col: row, input: columnCells[row][col]});
    }
    for (const [id, orientation, end] of [[sheetId, "columns", {row: 2, col: 3}], [secondId, "rows", {row: 3, col: 2}]] as const) {
      const base = definition({type: "bubble", source: {kind: "range", sheetId: id, orientation, range: {start: {row: 0, col: 0}, end}}});
      await commit({kind: "chart.create", definition: {...base, sheetId: id, anchor: {...base.anchor, cell: {row: 0, col: 6}}}});
    }
    const project = (id: string) => {
      const data = runtime.snapshot().chartData(id)!;
      expect(data).not.toBeNull();
      expect(data.series).toHaveLength(1);
      return {categories: data.categories.map(category => category.text), name: data.series[0].name,
        values: data.series[0].points.map(point => point.y.numericValue),
        xValues: data.series[0].points.map(point => point.x?.numericValue),
        bubbleSizes: data.series[0].points.map(point => point.bubbleSize?.numericValue)};
    };
    expect(project("object-2")).toEqual(project(objectId));
    expect(project(objectId)).toMatchObject({categories: ["A", "B"], values: [10, 20], xValues: [1, 2], bubbleSizes: [100, 200]});
  } finally {runtime.dispose();}
});

it("joins mismatched role lengths by logical index without shifting values", async () => {
  const {runtime, commit} = fixture();
  try {
    const values = [[4, 0, "1"], [5, 0, "2"], [0, 1, "10"], [1, 1, "20"], [2, 1, "30"],
      [8, 2, "100"], [9, 2, "200"], [10, 2, "300"]] as const;
    for (const [row, col, input] of values) await commit({kind: "cells.edit", sheetId, row, col, input});
    await commit({kind: "chart.create", definition: definition({type: "bubble", dataOptions: {includeHiddenRows: false},
      series: [{xValuesSource: range(4, 0, 5, 0), valuesSource: range(0, 1, 2, 1), bubbleSizeSource: range(8, 2, 10, 2)}]})});
    await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 4, hidden: true}]});
    const points = runtime.snapshot().chartData(objectId)!.series[0].points;
    expect(points.map(point => point.index)).toEqual([1]);
    expect(points.map(point => point.x?.numericValue)).toEqual([2]);
    expect(points.map(point => point.y.numericValue)).toEqual([20]);
    expect(points.map(point => point.bubbleSize?.numericValue)).toEqual([200]);
  } finally {runtime.dispose();}
});

it("omits a fully hidden first series without suppressing a later visible series", async () => {
  const {runtime, commit} = fixture(), secondId = "sheet-2";
  try {
    await commit({kind: "sheet.create", name: "Sheet2"});
    for (const id of [sheetId, secondId]) for (const [row, col, input] of cells) await commit({kind: "cells.edit", sheetId: id, row, col, input});
    await commit({kind: "chart.create", definition: definition({type: "bubble", dataOptions: {includeHiddenRows: false},
      series: [explicit(sheetId, "Hidden"), explicit(secondId, "Visible")]})});
    for (const index of [0, 1, 2]) await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index, hidden: true}]});
    const series = runtime.snapshot().chartData(objectId)!.series;
    expect(series).toHaveLength(1);
    expect(series[0].name).toBe("Visible");
    expect(series[0].points.map(point => point.x?.numericValue)).toEqual([1, 2, 3]);
    expect(series[0].points.map(point => point.y.numericValue)).toEqual([10, 20, 30]);
    expect(series[0].points.map(point => point.bubbleSize?.numericValue)).toEqual([100, 200, 300]);
  } finally {runtime.dispose();}
});
