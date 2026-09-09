import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
const id = "sheet-1", origin = {row: 0, col: 0}, target = {row: 4, col: 4};
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result)); return result;
}
it("allows same-sheet origin overlap because the target payload is detached", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  try {
    await commit(runtime, {kind: "sheet.rename", sheetId: id, name: "Target"});
    const sourcePoint = {row: 6, col: 4};
    await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{...sourcePoint, input: "snapshot"}]});
    const source = runtime.snapshot().captureRange(id, {start: sourcePoint, end: sourcePoint}), before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    const result = await commit(runtime, {kind: "range.paste", source, targetSheetId: id, targetStart: target, targetPlacement: {kind: "insertCells", shift: "down"}});
    stop(); expect(notify).toHaveBeenCalledTimes(1);
    expect(runtime.snapshot().cell(id, target)?.input).toBe("snapshot");
    expect(runtime.snapshot().cell(id, {row: 7, col: 4})?.input).toBe("snapshot");
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(after); loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
it("rolls a rejecting DV write back without publishing", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 8}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{...origin, input: "Invalid"}]});
    await commit(runtime, {kind: "dataValidation.create", sheetId: id, definition: {ranges: [{start: origin, end: origin}],
      condition: {kind: "list", source: {kind: "literal", values: ["Allowed"]}}, invalidBehavior: "reject", allowBlank: false}});
    const source = runtime.snapshot().captureRange(id, {start: origin, end: origin}), before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    expect(await runtime.execute({kind: "range.paste", source, targetSheetId: id, targetStart: target, targetPlacement: {kind: "insertCells", shift: "down"}})).toMatchObject({status: "rejected", code: "dataValidation"});
    stop(); expect(notify).not.toHaveBeenCalled(); expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document()).toEqual(before.document()); expect(runtime.snapshot().revision).toBe(before.revision);
  } finally {runtime.dispose();}
});
it("commits once and preserves a warning from the final DV write", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 8}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId: id, writes: [{...origin, input: "Invalid"}]});
    await commit(runtime, {kind: "dataValidation.create", sheetId: id, definition: {ranges: [{start: origin, end: origin}],
      condition: {kind: "list", source: {kind: "literal", values: ["Allowed"]}}, invalidBehavior: "warn", allowBlank: false}});
    const source = runtime.snapshot().captureRange(id, {start: origin, end: origin}), before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    const result = await commit(runtime, {kind: "range.paste", source, targetSheetId: id, targetStart: target, targetPlacement: {kind: "insertCells", shift: "down"}});
    stop(); expect(notify).toHaveBeenCalledTimes(1); expect(runtime.snapshot().revision).toBe(before.revision + 1);
    expect(result.validation).toEqual([{sheetId: id, row: 4, col: 4, ruleId: "rule-2", constraint: "list", behavior: "warn", allowedValues: ["Allowed"]}]);
    expect(runtime.snapshot().cell(id, target)?.input).toBe("Invalid");
  } finally {runtime.dispose();}
});
