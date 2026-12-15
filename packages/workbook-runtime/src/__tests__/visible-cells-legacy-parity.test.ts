import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
import {readVisibleRanges} from "../read-visible-ranges";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";

it("finds visible cells within a bounded range", async () => {
  const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 3, col: 3}};
  const expected = [
    {start: {row: 0, col: 0}, end: {row: 0, col: 1}},
    {start: {row: 0, col: 3}, end: {row: 0, col: 3}},
    {start: {row: 2, col: 0}, end: {row: 2, col: 1}},
    {start: {row: 2, col: 3}, end: {row: 2, col: 3}},
  ];
  // Preserve the original derived-mask fixture at the visibility reader boundary.
  expect(readVisibleRanges({hiddenRows: {1: true}, hiddenColumns: {2: true}, filteredRows: {3: true}},
    [range], createCalculationBudget(resolveCalculationLimits()))).toEqual(expected);
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot(), result = await runtime.execute(command);
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect(runtime.snapshot().visibleRanges(sheetId, [range])).toEqual(before.visibleRanges(sheetId, [range]));
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after.document());
    expect(runtime.snapshot().visibleRanges(sheetId, [range])).toEqual(after.visibleRanges(sheetId, [range]));
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().visibleRanges(sheetId, [range])).toEqual(after.visibleRanges(sheetId, [range]));}
    finally {loaded.runtime.dispose();}
  }
  try {
    await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}]});
    await commit({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 2, hidden: true}]});
    // Public filters derive their row mask. Supplementary values are outside A:D.
    for (const [row, input] of [[0, "Visibility"], [1, "keep"], [2, "keep"], [3, "drop"]] as const)
      await commit({kind: "cells.write", sheetId, writes: [{row, col: 4, input}]});
    await commit({kind: "filter.set", target: {kind: "range", sheetId},
      range: {start: {row: 0, col: 4}, end: {row: 3, col: 4}}, criteria: {4: {type: "oneOf", values: ["keep"]}}});
    expect(runtime.snapshot().visibleRanges(sheetId, [range])).toEqual([
      {start: {row: 0, col: 0}, end: {row: 2, col: 1}},
      {start: {row: 0, col: 3}, end: {row: 2, col: 3}},
    ]);
  } finally {runtime.dispose();}
});
