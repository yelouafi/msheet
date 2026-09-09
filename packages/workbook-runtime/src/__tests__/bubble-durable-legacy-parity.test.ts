import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type ChartDefinition} from "../index";
const sheetId = "sheet-1", objectId = "object-1";
const range = (r1: number, c1: number, r2: number, c2: number) => ({sheetId, range: {start: {row: r1, col: c1}, end: {row: r2, col: c2}}});
const definition = (chart: ChartDefinition["chart"]): ChartDefinition => ({sheetId, name: "Bubble", zIndex: 0,
  anchor: {cell: {row: 0, col: 5}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart});
function fixture() {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot(), result = await runtime.execute(command);
    expect(result.status).toBe("committed");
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

it("exposes unfiltered inferred role ranges independently from rendering", async () => {
  const {runtime, commit} = fixture();
  try {
    for (const [row, col, input] of [[0, 0, "Label"], [0, 1, "X"], [0, 2, "Y"], [0, 3, "Size"],
      [1, 0, "A"], [1, 1, "1"], [1, 2, "10"], [1, 3, "100"], [2, 0, "B"], [2, 1, "2"], [2, 2, "20"], [2, 3, "200"]] as const)
      await commit({kind: "cells.edit", sheetId, row, col, input});
    await commit({kind: "chart.create", definition: definition({type: "bubble", dataOptions: {includeHiddenRows: false},
      source: {kind: "range", orientation: "columns", ...range(0, 0, 2, 3)}})});
    await commit({kind: "sheet.setAxisRangeVisibility", sheetId, axis: "row", ranges: [{start: 1, end: 2}], hidden: true});
    expect(runtime.snapshot().chartData(objectId)?.series).toEqual([]);
    expect(runtime.snapshot().chartSeriesDefinitions(objectId)).toMatchObject({inferred: true, implicitBubblePresentationIndex: 1,
      implicitBubbleRoles: {bubbleSizeSource: range(1, 3, 2, 3), xValuesSource: range(1, 1, 2, 1), valuesSource: range(1, 2, 2, 2)}});
  } finally {runtime.dispose();}
});

it("derives all three roles from a headerless implicit source", async () => {
  const {runtime, commit} = fixture();
  try {
    for (const [row, col, input] of [[1, 1, "1"], [1, 2, "10"], [1, 3, "25"], [2, 1, "2"], [2, 2, "20"],
      [2, 3, "100"], [3, 1, "3"], [3, 2, "30"], [3, 3, "225"]] as const) await commit({kind: "cells.edit", sheetId, row, col, input});
    await commit({kind: "chart.create", definition: definition({type: "bubble", source: {kind: "range", orientation: "columns", ...range(1, 1, 3, 3)}})});
    const definitions = runtime.snapshot().chartSeriesDefinitions(objectId)!;
    expect(definitions).toMatchObject({inferred: true, implicitBubbleRoles: {
      bubbleSizeSource: range(1, 3, 3, 3), xValuesSource: range(1, 1, 3, 1), valuesSource: range(1, 2, 3, 2)}});
    expect(definitions.sourceCategorySource).toBeUndefined();
    expect(definitions.implicitBubbleRoles?.nameSource).toBeUndefined();
    const data = runtime.snapshot().chartData(objectId)!;
    expect(data.categories.map(category => category.text)).toEqual(["1", "2", "3"]);
    expect(data.series).toHaveLength(1);
    expect(data.series[0].name).toBe("Series 1");
    expect(data.series[0].points.map(point => point.bubbleSize?.numericValue)).toEqual([25, 100, 225]);
    expect(data.series[0].points.map(point => point.x?.numericValue)).toEqual([1, 2, 3]);
    expect(data.series[0].points.map(point => point.y.numericValue)).toEqual([10, 20, 30]);
    expect(data.series[0]).not.toHaveProperty("label");
  } finally {runtime.dispose();}
});
