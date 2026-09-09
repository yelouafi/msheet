import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it.each([false, true])("keeps moved data-bar thresholds evaluable at a covered anchor (cross-sheet: %s)", async crossSheet => {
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
    const result = await runtime.execute({kind: "range.move", sourceSheetId,
      sourceRange: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, targetSheetId, targetStart: {row: 3, col: 3}});
    expect(result.status, JSON.stringify(result)).toBe("committed");
    if (result.status !== "committed") throw Error("Expected move commit");
    const after = runtime.snapshot().document(), rule = after.sheets[targetSheetId].conditionalFormats![0];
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

it("follows a moved threshold anchor across disjoint coverage while retaining one population", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    await runtime.execute({kind: "cells.editMany", sheetId, writes: [
      {row: 0, col: 0, input: "0"}, {row: 1, col: 0, input: "5"}, {row: 2, col: 0, input: "10"},
      {row: 0, col: 1, input: "0"}, {row: 1, col: 1, input: "20"},
    ]});
    await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}], condition: {type: "dataBar", color: "#0000ff",
        min: {type: "formula", value: {kind: "formula", formula: "=B1"}},
        max: {type: "formula", value: {kind: "formula", formula: "=B2"}}}, format: {},
    }});
    expect((await runtime.execute({kind: "range.move", sourceSheetId: sheetId,
      sourceRange: {start: {row: 0, col: 0}, end: {row: 0, col: 1}}, targetSheetId: sheetId, targetStart: {row: 7, col: 0}})).status).toBe("committed");
    const rules = runtime.snapshot().sheet(sheetId).conditionalFormats!;
    expect(rules).toHaveLength(1);
    expect(rules[0].formulaAnchor).toEqual({row: 7, col: 0});
    expect(rules[0].ranges).toEqual([{start: {row: 1, col: 0}, end: {row: 2, col: 0}}, {start: {row: 7, col: 0}, end: {row: 7, col: 0}}]);
    expect(rules[0].condition).toMatchObject({min: {value: {formula: "=B8"}}, max: {value: {formula: "=B2"}}});
    expect(runtime.snapshot().formats(sheetId, rules[0].ranges[0]).map(entry => entry.format?.dataBar?.ratio)).toEqual([0.25, 0.5]);
  } finally {runtime.dispose();}
});
