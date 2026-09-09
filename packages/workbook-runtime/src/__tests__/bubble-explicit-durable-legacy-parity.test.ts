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

it("retains incomplete explicit roles and literal-name precedence", async () => {
  const {runtime, commit} = fixture();
  try {
    for (const [row, col, input] of [[0, 0, "Cell name"], [1, 1, "1"], [2, 1, "2"]] as const) await commit({kind: "cells.edit", sheetId, row, col, input});
    const xValuesSource = range(1, 1, 2, 1);
    await commit({kind: "chart.create", definition: definition({type: "bubble", series: [{name: "Literal name", nameSource: {cell: {row: 0, col: 0}, sheetId}, xValuesSource}]})});
    const definitions = runtime.snapshot().chartSeriesDefinitions(objectId)!;
    expect(definitions).toMatchObject({inferred: false, seriesNames: ["Literal name"], series: [{name: "Literal name", xValuesSource}]});
    expect(definitions.series[0].valuesSource).toBeUndefined();
  } finally {runtime.dispose();}
});

it("retains source labels when explicit Y and sourceIndex coexist", async () => {
  const {runtime, commit} = fixture(), roleSheetId = "sheet-2";
  try {
    await commit({kind: "sheet.create", name: "Sheet2"});
    for (const [row, col, input] of [[0, 0, "Label"], [0, 1, "X"], [0, 2, "Y"], [0, 3, "Size"],
      [1, 0, "A"], [1, 1, "1"], [1, 2, "10"], [1, 3, "100"], [2, 0, "B"], [2, 1, "2"], [2, 2, "20"], [2, 3, "200"]] as const)
      await commit({kind: "cells.edit", sheetId, row, col, input});
    for (const [row, col, input] of [[0, 0, "1"], [1, 0, "2"], [0, 1, "70"], [1, 1, "80"], [0, 2, "100"], [1, 2, "200"]] as const)
      await commit({kind: "cells.edit", sheetId: roleSheetId, row, col, input});
    const roleRange = (col: number) => ({...range(0, col, 1, col), sheetId: roleSheetId});
    await commit({kind: "chart.create", definition: definition({type: "bubble",
      source: {kind: "range", orientation: "columns", ...range(0, 0, 2, 3)},
      series: [{bubbleSizeSource: roleRange(2), sourceIndex: 1, valuesSource: roleRange(1), xValuesSource: roleRange(0)}]})});
    const definitions = runtime.snapshot().chartSeriesDefinitions(objectId)!;
    expect(definitions.sourceSeries?.map(series => series.sourceIndex)).toEqual([0, 1, 2]);
    expect(definitions.sourceSeries?.[1]).toMatchObject({name: "Y", nameSource: {cell: {row: 0, col: 2}, sheetId}});
    expect(definitions.seriesNames).toEqual(["Y"]);
    expect(definitions.series[0]).toMatchObject({sourceIndex: 1, valuesSource: roleRange(1)});
    for (const projection of ["visible", "unfiltered"] as const) {
      const data = runtime.snapshot().chartData(objectId, projection)!;
      expect(data.categories.map(category => category.text)).toEqual(["A", "B"]);
      expect(data.series).toHaveLength(1);
      expect(data.series[0]).toMatchObject({name: "Y", sourceIndex: 1});
      expect(data.series[0].points.map(point => point.y.numericValue)).toEqual([70, 80]);
    }
  } finally {runtime.dispose();}
});
