import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it.each(["rows", "cells"] as const)("projects ordinary conditional-format history after a name rename and another %s insertion", async operation => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    await runtime.execute({kind: "name.setFormula", name: "Rate", sheetId, baseCell: {row: 0, col: 0}, refersTo: "=5"});
    await runtime.execute({kind: "cells.editMany", sheetId, writes: [
      {row: 1, col: 1, input: "10"}, {row: 2, col: 1, input: "0"},
    ]});
    await runtime.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}],
      condition: {type: "formula", formula: "=B2>Rate"}, format: {bold: true},
    }});
    await runtime.execute({kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1});
    expect((await runtime.execute({kind: "name.rename", name: "Rate", newName: "Threshold"})).status).toBe("committed");
    const before = runtime.snapshot().document();
    const result = await runtime.execute(operation === "rows"
      ? {kind: "sheet.spliceAxis", sheetId, axis: "row", operation: "insert", index: 0, count: 1}
      : {kind: "range.shiftCells", sheetId, axis: "row", operation: "insert", range: {start: {row: 0, col: 0}, end: {row: 0, col: 1}}});
    expect(result.status, JSON.stringify(result)).toBe("committed");
    if (result.status !== "committed") throw Error("Expected a structural commit");
    const after = runtime.snapshot().document();
    expect(after.sheets[sheetId].conditionalFormats![0].condition).toEqual({type: "formula", formula: "=B4>Threshold"});
    const range = {start: {row: 2, col: 0}, end: {row: 3, col: 0}};
    expect(runtime.snapshot().formats(sheetId, range).map(entry => entry.format?.bold)).toEqual([true, undefined]);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error("Expected reload");
    try {expect(loaded.runtime.snapshot().formats(sheetId, range).map(entry => entry.format?.bold)).toEqual([true, undefined]);}
    finally {loaded.runtime.dispose();}
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});
