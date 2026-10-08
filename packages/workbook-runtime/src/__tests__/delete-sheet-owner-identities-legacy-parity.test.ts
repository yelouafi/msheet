import {expect, it, vi} from "vitest";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {createWorkbookRuntime, loadWorkbookRuntime, importWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand, type WorkbookDocument} from "../index";
const options = {formulaFunctionPacks: [aggregates]}, sheetId = "sheet-1";
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed"); return result;
}
function reject(document: WorkbookDocument) {
  expect(loadWorkbookRuntime(document, options, () => {})).toMatchObject({status: "rejected", code: "invalidDocument"});
  const {results, ...authored} = document;
  expect(importWorkbookRuntime({authored, retainedPivots: results.pivots, evaluation: results.evaluation}, options, () => {}))
    .toMatchObject({status: "rejected", code: "invalidDocument"});
}
async function history(runtime: WorkbookRuntime, command: WorkbookCommand, verify: () => void) {
  const before = runtime.snapshot(), original = before.document(), listener = vi.fn(), unsubscribe = runtime.subscribe(listener);
  try {
    const result = await commit(runtime, command); if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot(), deleted = after.document();
    expect(listener).toHaveBeenCalledTimes(1); expect(after.revision).toBe(before.revision + 1); verify();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(original);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(deleted);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(deleted)), options, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(deleted);} finally {loaded.runtime.dispose();}
    expect(before.document()).toEqual(original); expect(after.document()).toEqual(deleted);
  } finally {unsubscribe();}
}

it("rejects duplicate sheet identities and rewrites only the valid affected formula-cell owner", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 8, ...options}, () => {});
  try {
    for (const [row, name] of [[1, "T"], [4, "U"]] as const) {
      await commit(runtime, {kind: "cells.write", sheetId, writes: ["First", "Removed", "Last"].map((input, index) => ({row, col: index + 1, input}))});
      await commit(runtime, {kind: "table.create", sheetId, name, start: {row, col: 1}, end: {row: row + 1, col: 3}});
    }
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"}); await commit(runtime, {kind: "sheet.create", name: "Sheet3"});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "=1"}]});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-3", writes: [{row: 0, col: 0, input: "=T[Removed]"}]});
    const before = runtime.snapshot(), malformed = JSON.parse(JSON.stringify(before.document()));
    malformed.sheets["sheet-2"].id = "duplicate-sheet-id"; malformed.sheets["sheet-3"].id = "duplicate-sheet-id";
    reject(malformed); expect(runtime.snapshot()).toBe(before);
    await history(runtime, {kind: "range.shiftCells", sheetId, axis: "column", operation: "delete", range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}}, () => {
      expect(runtime.snapshot().cellEditorInput("sheet-2", {row: 0, col: 0})).toBe("=1");
      expect(runtime.snapshot().cellEditorInput("sheet-3", {row: 0, col: 0})).toBe("=#REF!");
      expect(runtime.snapshot().sheet("sheet-2").id).toBe("sheet-2"); expect(runtime.snapshot().sheet("sheet-3").id).toBe("sheet-3");
    });
  } finally {runtime.dispose();}
});

it.each(["row", "column"] as const)("rejects a divergent sheet ID and discards a doomed %s formula before deletion preflight", async axis => {
  const runtime = createWorkbookRuntime({rows: 6, cols: 6, ...options}, () => {}), point = {row: 1, col: 1};
  try {
    const formula = axis === "row" ? "=SUM(A1:B3)" : "=SUM(A1:C2)";
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{...point, input: formula}]});
    const before = runtime.snapshot(), malformed = JSON.parse(JSON.stringify(before.document()));
    malformed.sheets[sheetId].id = "divergent-internal-sheet-id"; reject(malformed);
    expect(before.cellEditorInput(sheetId, point)).toBe(formula);
    const query = {sheetId, axis, operation: "delete" as const, range: {start: point, end: point}};
    expect((await runtime.checkCellShift(query)).status).toBe("available"); expect(runtime.snapshot()).toBe(before);
    await history(runtime, {kind: "range.shiftCells", ...query}, () => {expect(runtime.snapshot().cell(sheetId, point)).toBeUndefined();});
  } finally {runtime.dispose();}
});
