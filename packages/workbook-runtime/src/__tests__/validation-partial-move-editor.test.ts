import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it.each([false, true])("projects partial validation moves at each surviving owner's anchor (cross-sheet: %s)", async crossSheet => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), sourceSheetId = "sheet-1", targetSheetId = crossSheet ? "sheet-2" : sourceSheetId;
  try {
    if (crossSheet) await runtime.execute({kind: "sheet.create", name: "Target"});
    await runtime.execute({kind: "name.setFormula", name: "Limit", sheetId: sourceSheetId, baseCell: {row: 0, col: 0}, refersTo: "=5"});
    await runtime.execute({kind: "cells.write", sheetId: sourceSheetId, writes: [10, 20, 30].flatMap((value, row) => [
      {row, col: 0, input: String(value + 5)}, {row, col: 1, input: String(value)},
    ])});
    await runtime.execute({kind: "dataValidation.create", sheetId: sourceSheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}], allowBlank: false, invalidBehavior: "reject",
      condition: {kind: "number", mode: "decimal", operator: "equal", operand: {kind: "formula", formula: "=B1+Limit"}, formulaAnchor: {row: 0, col: 0}},
    }});
    await runtime.execute({kind: "sheet.spliceAxis", sheetId: sourceSheetId, axis: "row", operation: "insert", index: 10, count: 1});
    await runtime.execute({kind: "name.rename", name: "Limit", newName: "Threshold"});
    const before = runtime.snapshot().document();
    const moved = await runtime.execute({kind: "range.move", sourceSheetId,
      sourceRange: {start: {row: 0, col: 0}, end: {row: 0, col: 1}}, targetSheetId, targetStart: {row: 3, col: 3}});
    expect(moved.status).toBe("committed");
    if (moved.status !== "committed") throw new Error("Expected move");
    const after = runtime.snapshot().document(), targetRule = runtime.snapshot().sheet(targetSheetId).dataValidationRules![0];
    expect(targetRule.condition).toMatchObject({operand: {kind: "formula", formula: "=E4+Threshold"}, formulaAnchor: {row: 3, col: 3}});
    const sourceRule = runtime.snapshot().sheet(sourceSheetId).dataValidationRules![0];
    if (crossSheet) expect(sourceRule.condition).toMatchObject({operand: {kind: "formula", formula: "=B2+Threshold"}, formulaAnchor: {row: 1, col: 0}});
    else expect(sourceRule.ranges).toEqual([
      {start: {row: 1, col: 0}, end: {row: 2, col: 0}}, {start: {row: 3, col: 3}, end: {row: 3, col: 3}},
    ]);
    await runtime.restore(moved.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(moved.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (const [sheetId, point, source, value] of [
        [sourceSheetId, {row: 1, col: 0}, {row: 1, col: 1}, 21],
        [targetSheetId, {row: 3, col: 3}, {row: 3, col: 4}, 11],
      ] as const) {
        await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{...source, input: String(value)}]});
        expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{...point, input: String(value + 5)}]})).status).toBe("committed");
        expect((await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{...point, input: String(value)}]})).status).toBe("rejected");
      }
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
