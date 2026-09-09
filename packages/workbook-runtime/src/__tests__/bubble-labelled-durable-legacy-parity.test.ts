import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type ChartDefinition} from "../index";
const sheetId = "sheet-1", objectId = "object-1";
const definition = (chart: ChartDefinition["chart"]): ChartDefinition => ({sheetId, name: "Bubble", zIndex: 0,
  anchor: {cell: {row: 0, col: 6}, offsetX: 0, offsetY: 0, width: 300, height: 200}, chart});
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

it.each([
    {
      orientation: "columns" as const,
      cells: [
        [1, 1, "Alpha"], [1, 2, "not-a-number"], [1, 3, "10"], [1, 4, "25"],
        [2, 1, "Beta"], [2, 2, "2"], [2, 3, "20"], [2, 4, "100"],
        [3, 1, "Gamma"], [3, 2, "3"], [3, 3, "30"], [3, 4, "225"],
      ] as const,
      sourceRange: { start: { row: 1, col: 1 }, end: { row: 3, col: 4 } },
      expectedRoles: {
        size: { start: { row: 1, col: 4 }, end: { row: 3, col: 4 } },
        x: { start: { row: 1, col: 2 }, end: { row: 3, col: 2 } },
        y: { start: { row: 1, col: 3 }, end: { row: 3, col: 3 } },
      },
      expectedValues: {
        size: [25, 100, 225],
        x: [null, 2, 3],
        y: [10, 20, 30],
      },
    },
    {
      orientation: "rows" as const,
      cells: [
        [1, 1, "Alpha"], [1, 2, "Beta"], [1, 3, "Gamma"],
        [2, 1, "1"], [2, 2, "2"], [2, 3, "3"],
        [3, 1, ""], [3, 2, "20"], [3, 3, "30"],
        [4, 1, "25"], [4, 2, "100"], [4, 3, "225"],
      ] as const,
      sourceRange: { start: { row: 1, col: 1 }, end: { row: 4, col: 3 } },
      expectedRoles: {
        size: { start: { row: 4, col: 1 }, end: { row: 4, col: 3 } },
        x: { start: { row: 2, col: 1 }, end: { row: 2, col: 3 } },
        y: { start: { row: 3, col: 1 }, end: { row: 3, col: 3 } },
      },
      expectedValues: {
        size: [25, 100, 225],
        x: [1, 2, 3],
        y: [null, 20, 30],
      },
    },

])("keeps every point in a headerless labelled $orientation layout", async ({cells, expectedRoles, expectedValues, orientation, sourceRange}) => {
  const {runtime, commit} = fixture();
  try {
    for (const [row, col, input] of cells) {
      if (input === "") {
        const before = runtime.snapshot();
        expect((await runtime.execute({kind: "cells.edit", sheetId, row, col, input})).status).toBe("unchanged");
        expect(runtime.snapshot()).toBe(before);
      } else await commit({kind: "cells.edit", sheetId, row, col, input});
    }
    await commit({kind: "chart.create", definition: definition({type: "bubble", source: {kind: "range", orientation, range: sourceRange, sheetId}})});
    const definitions = runtime.snapshot().chartSeriesDefinitions(objectId)!;
    expect(definitions).toMatchObject({inferred: true, implicitBubbleRoles: {
      bubbleSizeSource: {range: expectedRoles.size, sheetId}, xValuesSource: {range: expectedRoles.x, sheetId}, valuesSource: {range: expectedRoles.y, sheetId},
    }});
    expect(definitions.sourceCategorySource).toBeDefined();
    expect(definitions.implicitBubbleRoles?.nameSource).toBeUndefined();
    for (const projection of ["visible", "unfiltered"] as const) {
      const data = runtime.snapshot().chartData(objectId, projection)!;
      expect(data.categories.map(category => category.text)).toEqual(["Alpha", "Beta", "Gamma"]);
      expect(data.categories.every(category => category.cell !== null)).toBe(true);
      expect(data.series).toHaveLength(1);
      expect(data.series[0].name).toBe("Series 1");
      expect(data.series[0].points.map(point => point.bubbleSize?.numericValue)).toEqual(expectedValues.size);
      expect(data.series[0].points.map(point => point.x?.numericValue)).toEqual(expectedValues.x);
      expect(data.series[0].points.map(point => point.y.numericValue)).toEqual(expectedValues.y);
      expect(data.series[0].points.map(point => point.index)).toEqual([0, 1, 2]);
      expect(data.series[0]).not.toHaveProperty("label");
    }
  } finally {runtime.dispose();}
});
