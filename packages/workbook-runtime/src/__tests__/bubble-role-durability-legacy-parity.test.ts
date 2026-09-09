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

it.each(["X", "Y", "size"] as const)("keeps a source-less series with a missing %s role durable", async missing => {
  const {runtime, commit} = fixture();
  try {
    for (const [row, col, input] of cells) await commit({kind: "cells.edit", sheetId, row, col, input});
    const expected = {name: `Missing ${missing}`,
      ...(missing === "X" ? {} : {xValuesSource: range(0, 0, 2, 0)}),
      ...(missing === "Y" ? {} : {valuesSource: range(0, 1, 2, 1)}),
      ...(missing === "size" ? {} : {bubbleSizeSource: range(0, 2, 2, 2)})};
    await commit({kind: "chart.create", definition: definition({type: "bubble", series: [expected]})});
    const before = runtime.snapshot();
    runtime.snapshot().chartData(objectId);
    expect(runtime.snapshot().chartSeriesDefinitions(objectId)?.series).toEqual([expected]);
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document()).toEqual(before.document());
  } finally {runtime.dispose();}
});

it("does not add or remove durable role references during workbook resolution", async () => {
  const {runtime, commit} = fixture();
  try {
    for (const [row, col, input] of [...cells, [0, 3, "4"], [1, 3, "5"], [2, 3, "6"], [0, 4, "40"], [1, 4, "50"], [2, 4, "60"],
      [0, 5, "400"], [1, 5, "500"], [2, 5, "600"]] as readonly (readonly [number, number, string])[])
      await commit({kind: "cells.edit", sheetId, row, col, input});
    const declared = [explicit(sheetId, "Complete"), {name: "Incomplete", valuesSource: range(0, 4, 2, 4), bubbleSizeSource: range(0, 5, 2, 5)}];
    const chart = {type: "bubble" as const, categorySource: range(0, 3, 2, 3), series: declared};
    const sourceDefinition = definition(chart);
    const anchoredDefinition = {...sourceDefinition, anchor: {...sourceDefinition.anchor, cell: {row: 0, col: 8}}};
    await commit({kind: "chart.create", definition: anchoredDefinition});
    const before = runtime.snapshot().document();
    runtime.snapshot().chartData(objectId);
    runtime.snapshot().chartData(objectId, "unfiltered");
    expect(runtime.snapshot().chartSeriesDefinitions(objectId)?.series).toEqual(declared);
    expect(runtime.snapshot().document()).toEqual(before);
    // Visibility options are authored in the new API, then read without mutation.
    await commit({kind: "chart.update", objectId, definition: {...anchoredDefinition, chart: {...chart,
      dataOptions: {includeFilteredRows: false, includeHiddenColumns: false, includeHiddenRows: false}}}});
    const configured = runtime.snapshot().document();
    runtime.snapshot().chartData(objectId);
    expect(runtime.snapshot().chartSeriesDefinitions(objectId)?.series).toEqual(declared);
    expect(runtime.snapshot().document()).toEqual(configured);
  } finally {runtime.dispose();}
});
