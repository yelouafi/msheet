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

it("resolves complete explicit roles when the configured global source is fully hidden", async () => {
  const {runtime, commit} = fixture(), roleSheetId = "sheet-2";
  try {
    await commit({kind: "sheet.create", name: "Sheet2"});
    for (const [row, col, input] of [[0, 0, "Label"], [0, 1, "Legacy"], [1, 0, "A"], [1, 1, "7"], [2, 0, "B"], [2, 1, "8"]] as const)
      await commit({kind: "cells.edit", sheetId, row, col, input});
    for (const [row, col, input] of cells) await commit({kind: "cells.edit", sheetId: roleSheetId, row, col, input});
    await commit({kind: "chart.create", definition: definition({type: "bubble", dataOptions: {includeHiddenColumns: false},
      series: [explicit(roleSheetId, "Explicit")], source: {kind: "range", orientation: "columns", ...range(0, 0, 2, 1)}})});
    await commit({kind: "sheet.setAxisRangeVisibility", sheetId, axis: "column", ranges: [{start: 0, end: 1}], hidden: true});
    const data = runtime.snapshot().chartData(objectId)!;
    expect(data.series).toHaveLength(1);
    expect(data.series[0].name).toBe("Explicit");
    expect(data.series[0].points.map(point => point.bubbleSize?.numericValue)).toEqual([100, 200, 300]);
    expect(data.series[0].points.map(point => point.y.numericValue)).toEqual([10, 20, 30]);
    expect(data.series[0].points.map(point => point.x?.numericValue)).toEqual([1, 2, 3]);
  } finally {runtime.dispose();}
});

it("keeps numeric categories as labels instead of filling a missing X role", async () => {
  const {runtime, commit} = fixture();
  try {
    for (const [row, col, input] of [[0, 0, "101"], [1, 0, "102"], [2, 0, "103"], [0, 1, "10"], [1, 1, "20"], [2, 1, "30"],
      [0, 2, "100"], [1, 2, "200"], [2, 2, "300"]] as const) await commit({kind: "cells.edit", sheetId, row, col, input});
    await commit({kind: "chart.create", definition: definition({type: "bubble", categorySource: range(0, 0, 2, 0),
      series: [{name: "Incomplete", valuesSource: range(0, 1, 2, 1), bubbleSizeSource: range(0, 2, 2, 2)}]})});
    const data = runtime.snapshot().chartData(objectId)!;
    expect(data.categories.map(category => category.text)).toEqual(expect.arrayContaining(["101", "102"]));
    expect(data.series[0].points.map(point => point.bubbleSize?.numericValue)).toEqual([100, 200, 300]);
    expect(data.series[0].points.map(point => point.y.numericValue)).toEqual([10, 20, 30]);
    expect(data.series[0].points.every(point => point.x === undefined)).toBe(true);
    expect(runtime.snapshot().chartSeriesDefinitions(objectId)?.series[0].xValuesSource).toBeUndefined();
  } finally {runtime.dispose();}
});
