import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
const origin = {row: 0, col: 0}, target = {row: 4, col: 4}, range = {start: origin, end: origin};
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result.commit;
}
it.each(["down", "right"] as const)("inserts copied cells %s with reference adjustment, rule history, one publication and reload", async shift => {
  for (const cross of [false, true]) {
    const runtime = createWorkbookRuntime({rows: 20, cols: 20}, () => {});
    try {
      const sourceId = "sheet-1", targetId = cross ? "sheet-2" : sourceId;
      await commit(runtime, {kind: "sheet.rename", sheetId: sourceId, name: "Source"});
      if (cross) await commit(runtime, {kind: "sheet.create", name: "Target"});
      const formula = cross ? "=B1+Target!E5" : "=B1+E5";
      await commit(runtime, {kind: "workbook.batch", commands: [
        {kind: "cells.write", sheetId: sourceId, writes: [{...origin, input: formula}]},
        {kind: "cells.write", sheetId: targetId, writes: [{...target, input: "7"}]},
        {kind: "conditionalFormat.create", sheetId: sourceId, definition: {ranges: [range], condition: {type: "formula", formula: `${formula}>0`}, format: {bgColor: "#ff0000"}}},
        {kind: "dataValidation.create", sheetId: sourceId, definition: {ranges: [range], allowBlank: true, invalidBehavior: "allow", condition: {kind: "customFormula", formula: `${formula}>0`, formulaAnchor: origin}}},
      ]});
      const source = runtime.snapshot().captureRange(sourceId, range), before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
      const result = await commit(runtime, {kind: "range.paste", source, targetSheetId: targetId, targetStart: target, targetPlacement: {kind: "insertCells", shift}});
      stop(); expect(notify).toHaveBeenCalledTimes(1);
      const expected = `=F5+${cross ? "Target!" : ""}${shift === "down" ? "I10" : "J9"}`;
      expect(runtime.snapshot().cell(targetId, target)?.input).toBe(expected);
      expect(runtime.snapshot().cell(targetId, shift === "down" ? {row: 5, col: 4} : {row: 4, col: 5})?.value).toEqual({kind: "number", value: 7});
      const after = runtime.snapshot().document(), sheet = after.sheets[targetId];
      expect(sheet.conditionalFormats?.at(-1)?.condition).toEqual({type: "formula", formula: `${expected}>0`});
      expect(sheet.dataValidationRules?.at(-1)?.condition).toMatchObject({kind: "customFormula", formula: `${expected}>0`});
      await runtime.restore(result.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
      await runtime.restore(result.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
      const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
      expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
      if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(after); loaded.runtime.dispose();}
    } finally {runtime.dispose();}
  }
});
it("allows the detached source to overlap the insertion lane and preserves its reusable capture", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [{...target, input: "=E6"}]});
    const source = runtime.snapshot().captureRange("sheet-1", {start: target, end: target});
    await commit(runtime, {kind: "range.paste", source, targetSheetId: "sheet-1", targetStart: target, targetPlacement: {kind: "insertCells", shift: "down"}});
    expect(runtime.snapshot().cell("sheet-1", target)?.input).toBe("=E7");
    expect(runtime.snapshot().cell("sheet-1", {row: 5, col: 4})?.input).toBe("=E7");
    await commit(runtime, {kind: "range.paste", source, targetSheetId: "sheet-1", targetStart: origin});
    expect(runtime.snapshot().cell("sheet-1", origin)?.input).toBe("=A2");
  } finally {runtime.dispose();}
});
it("rejects detached reference overflow without publishing any part of the batch", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId: "sheet-1", writes: [{...origin, input: "=E10"}, {...target, input: "7"}]});
    const source = runtime.snapshot().captureRange("sheet-1", range), before = runtime.snapshot(), notify = vi.fn(), stop = runtime.subscribe(notify);
    const result = await runtime.execute({kind: "range.paste", source, targetSheetId: "sheet-1", targetStart: target, targetPlacement: {kind: "insertCells", shift: "down"}});
    expect(result).toMatchObject({status: "rejected", code: "invalidRangePaste"});
    expect(runtime.snapshot()).toBe(before); expect(notify).not.toHaveBeenCalled(); stop();
  } finally {runtime.dispose();}
});
