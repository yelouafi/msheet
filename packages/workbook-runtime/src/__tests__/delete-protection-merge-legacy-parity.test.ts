import {expect, it, vi} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

async function verify(mode: "merge" | "locked" | "partial" | "open", axis: "row" | "column" = "row") {
  const runtime = createWorkbookRuntime({rows: 8, cols: 8}, () => {}), sheetId = "sheet-1", cell = {row: 1, col: 1};
  const commit = async (command: WorkbookCommand) => {
    const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
  };
  try {
    if (mode === "merge") await commit({kind: "cells.merge", sheetId, range: {start: cell, end: axis === "row" ? {row: 2, col: 1} : {row: 1, col: 2}}, mode: "all", coveredContent: "discard"});
    else {
      await commit({kind: "cells.write", sheetId, writes: [{...cell, input: "remove"}, ...(mode === "open" ? [{...(axis === "row" ? {row: 2, col: 1} : {row: 1, col: 2}), input: "survive"}] : [])]});
      await commit({kind: "sheet.protect", sheetId, definition: {permissions: {...defaults, ...(mode === "open" ? {} : {deleteRows: true, deleteColumns: true})},
        ...(mode === "locked" ? {} : {editableRanges: [{name: mode === "open" ? "Complete lane" : "Partial lane", ranges: [{start: cell, end: axis === "row" ? {row: mode === "open" ? 7 : 6, col: 1} : {row: 1, col: mode === "open" ? 7 : 6}}], access: {kind: "open"}}]})}});
    }
    const before = runtime.snapshot(), original = before.document(), listener = vi.fn(), unsubscribe = runtime.subscribe(listener);
    const result = await runtime.execute({kind: "range.shiftCells", sheetId, operation: "delete", axis, range: {start: cell, end: cell}});
    unsubscribe();
    if (mode === "locked" || mode === "partial") {
      expect(result).toMatchObject({status: "rejected", code: "worksheetProtected"});
      expect(runtime.snapshot()).toBe(before); expect(runtime.snapshot().document()).toEqual(original); expect(listener).not.toHaveBeenCalled();
      return;
    }
    expect(result.status, JSON.stringify(result)).toBe("committed"); if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot(), deleted = after.document();
    if (mode === "merge") expect(after.sheet(sheetId).merges).toEqual({});
    else {expect(after.cellEditorInput(sheetId, cell)).toBe("survive"); expect(after.sheet(sheetId).protection).toBeDefined();}
    expect(listener).toHaveBeenCalledTimes(1); expect(after.revision).toBe(before.revision + 1);
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(original);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(deleted);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(deleted)), {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(deleted);} finally {loaded.runtime.dispose();}
    expect(before.document()).toEqual(original); expect(after.document()).toEqual(deleted);
  } finally {runtime.dispose();}
}
it.each(["row", "column"] as const)("drops a merge collapsed to one cell by %s deletion", async axis => {await verify("merge", axis);});
it.each((["row", "column"] as const).flatMap(axis => (["locked", "partial"] as const).map(mode => ({axis, mode}))))("rejects the $mode protected lane despite deletion permissions on $axis", async ({mode, axis}) => {await verify(mode, axis);});
it.each(["row", "column"] as const)("allows deletion through the complete openly editable protected lane on %s", async axis => {await verify("open", axis);});
