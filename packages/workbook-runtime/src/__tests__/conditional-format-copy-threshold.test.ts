import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it.each([false, true])("keeps copied data-bar thresholds evaluable at a covered anchor (cross-sheet: %s)", async crossSheet => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), sourceSheetId = "sheet-1", targetSheetId = crossSheet ? "sheet-2" : sourceSheetId;
  try {
    if (crossSheet) await runtime.execute({kind: "sheet.create", name: "Target"});
    await runtime.execute({kind: "cells.editMany", sheetId: sourceSheetId, writes: [
      {row: 0, col: 0, input: "10"}, {row: 1, col: 0, input: "20"},
      {row: 0, col: 1, input: "0"}, {row: 1, col: 1, input: "30"},
    ]});
    await runtime.execute({kind: "conditionalFormat.create", sheetId: sourceSheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}], condition: {type: "dataBar", color: "#0000ff",
        min: {type: "formula", value: {kind: "formula", formula: "=B1"}},
        max: {type: "formula", value: {kind: "formula", formula: "=B2"}}}, format: {},
    }});
    const before = runtime.snapshot().document();
    const result = await runtime.execute({kind: "range.copy", sourceSheetId,
      sourceRange: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, targetSheetId, targetStart: {row: 3, col: 3}});
    expect(result.status, JSON.stringify(result)).toBe("committed");
    if (result.status !== "committed") throw Error("Expected copy commit");
    const after = runtime.snapshot().document(), rule = after.sheets[targetSheetId].conditionalFormats!.find(rule => rule.ranges[0].start.col === 3)!;
    expect(rule.formulaAnchor).toEqual({row: 3, col: 3});
    expect(rule.condition).toMatchObject({min: {value: {formula: "=E4"}}, max: {value: {formula: "=E5"}}});
    const range = {start: {row: 3, col: 3}, end: {row: 4, col: 3}};
    const bars = runtime.snapshot().formats(targetSheetId, range).map(entry => entry.format?.dataBar);
    expect(bars[0]).toMatchObject({color: "#0000ff", ratio: 1 / 3});
    expect(bars[1]).toMatchObject({color: "#0000ff", ratio: 2 / 3});
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error("Expected reload");
    try {expect(loaded.runtime.snapshot().formats(targetSheetId, range).map(entry => entry.format?.dataBar)).toEqual(bars);}
    finally {loaded.runtime.dispose();}
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});
