import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand, type WorkbookRangeCopySource} from "../index";
const origin = {row: 0, col: 0}, target = {row: 4, col: 4}, range = {start: origin, end: origin};
const create = () => createWorkbookRuntime({rows: 10, cols: 10}, () => {});
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result)); return result.commit;
}
async function place(runtime: WorkbookRuntime, source: WorkbookRangeCopySource, targetSheetId: string, expected: string) {
  const before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
  try {
    // These two original fixtures reference cells outside the insertion lane.
    // The captured expressions therefore need no insertion rewrite. This batch
    // is not evidence for the separate structural-reference placement cases.
    const result = await commit(runtime, {kind: "workbook.batch", commands: [
      {kind: "range.shiftCells", sheetId: targetSheetId, range: {start: target, end: target}, axis: "row", operation: "insert"},
      {kind: "range.paste", source, targetSheetId, targetStart: target},
    ]});
    expect(runtime.snapshot().cell(targetSheetId, target)?.input).toBe(expected);
    expect(notify).toHaveBeenCalledTimes(1); stop();
    const after = runtime.snapshot().document();
    expect((await runtime.restore(result.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(result.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(after); expect(loaded.runtime.snapshot().cell(targetSheetId, target)?.input).toBe(expected);}
    finally {loaded.runtime.dispose();}
  } finally {stop();}
}
it("accepts a detached payload after its source sheet was removed", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "sheet.rename", sheetId: "sheet-1", name: "Origin"});
    await commit(runtime, {kind: "sheet.create", name: "Target"});
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [{...origin, input: "=B1"}]});
    const source = runtime.snapshot().captureRange("sheet-1", range);
    await commit(runtime, {kind: "sheet.delete", sheetId: "sheet-1"});
    await place(runtime, source, "sheet-2", "=F5");
    expect(runtime.snapshot().sheets.map(sheet => sheet.name)).toEqual(["Target"]);
  } finally {runtime.dispose();}
});
it("keeps equal authored/effective host names stable for a foreign payload", async () => {
  const runtime = create(), foreign = create();
  try {
    await commit(runtime, {kind: "sheet.rename", sheetId: "sheet-1", name: "Report"});
    await commit(foreign, {kind: "sheet.rename", sheetId: "sheet-1", name: "Copy Origin"});
    await commit(foreign, {kind: "cells.write", sheetId: "sheet-1", writes: [{...origin, input: "='Copy Origin'!E5"}]});
    const source = foreign.snapshot().captureRange("sheet-1", range), original = foreign.snapshot();
    // Identical local IDs across runtimes must not rename a foreign qualifier.
    await place(runtime, source, "sheet-1", "='Copy Origin'!I9");
    expect(foreign.snapshot()).toBe(original); expect(foreign.snapshot().document()).toEqual(original.document());
  } finally {runtime.dispose(); foreign.dispose();}
});
