import {expect, it, vi} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {loadWorkbookRuntime, type WorkbookCommand} from "../index";

it.each(["conditional-format", "data-validation"] as const)("preserves a surviving %s formula when its affected table context disappears", async kind => {
  const runtime = new WorkbookRuntime({rows: 6, cols: 10}, () => {}), sheetId = "sheet-1";
  const commit = async (target: Pick<WorkbookRuntime, "execute">, command: WorkbookCommand) => {
    const result = await target.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed"); return result;
  };
  try {
    for (const [col, name] of [[1, "T"], [5, "U"]] as const) {
      await commit(runtime, {kind: "cells.write", sheetId, writes: ["First", "Removed", "Last"].map((input, index) => ({row: 1, col: col + index, input}))});
      await commit(runtime, {kind: "table.create", sheetId, name, start: {row: 1, col}, end: {row: 2, col: col + 2}});
    }
    const ranges = [{start: {row: 2, col: 0}, end: {row: 2, col: 3}}, {start: {row: 2, col: 5}, end: {row: 2, col: 7}}];
    await commit(runtime, kind === "conditional-format" ? {kind: "conditionalFormat.create", sheetId, definition: {
      ranges, condition: {type: "formula", formula: "=[@Removed]>0"}, format: {bold: true}}}
      : {kind: "dataValidation.create", sheetId, definition: {ranges, condition: {kind: "customFormula", formula: "=[@Removed]>0", formulaAnchor: ranges[0].start}, allowBlank: true, invalidBehavior: "reject"}});
    const before = runtime.snapshot(), original = before.document(), listener = vi.fn(), unsubscribe = runtime.subscribe(listener);
    const result = await commit(runtime, {kind: "range.shiftCells", sheetId, operation: "delete", axis: "column",
      range: {start: {row: 1, col: 1}, end: {row: 2, col: 3}}});
    unsubscribe(); if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot(), deleted = after.document(), sheet = after.sheet(sheetId);
    expect(after.tables["table-1"]).toBeUndefined();
    expect(after.tables["table-2"].columns.map(column => column.name)).toEqual(["First", "Removed", "Last"]);
    expect(after.tables["table-2"].range).toEqual({start: {row: 1, col: 2}, end: {row: 2, col: 4}});
    const rule = kind === "conditional-format" ? sheet.conditionalFormats![0] : sheet.dataValidationRules![0];
    expect(rule.ranges).toEqual([{start: {row: 2, col: 0}, end: {row: 2, col: 0}}, {start: {row: 2, col: 2}, end: {row: 2, col: 4}}]);
    expect(rule.condition).toMatchObject({formula: "=[@Removed]>0"});
    expect(listener).toHaveBeenCalledTimes(1); expect(after.revision).toBe(before.revision + 1);
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(original);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(deleted);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(deleted)), {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(deleted);
      for (const target of [runtime, loaded.runtime]) {
        await commit(target, {kind: "cells.write", sheetId, writes: [{row: 2, col: 3, input: "2"}]});
        if (kind === "conditional-format") {
          for (const col of [2, 3, 4]) expect(target.snapshot().format(sheetId, {row: 2, col}).format?.bold).toBe(true);
          expect(target.snapshot().format(sheetId, {row: 2, col: 0}).format?.bold).not.toBe(true);
          await commit(target, {kind: "cells.write", sheetId, writes: [{row: 2, col: 3, input: "-1"}]});
          for (const col of [2, 3, 4]) expect(target.snapshot().format(sheetId, {row: 2, col}).format?.bold).not.toBe(true);
        } else {
          await commit(target, {kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "9"}]});
          const accepted = target.snapshot();
          expect(await target.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 3, input: "-1"}]})).toMatchObject({status: "rejected", code: "dataValidation"});
          expect(target.snapshot()).toBe(accepted);
          await commit(target, {kind: "cells.write", sheetId, writes: [{row: 2, col: 0, input: "9"}]});
        }
      }
    } finally {loaded.runtime.dispose();}
    expect(before.document()).toEqual(original); expect(after.document()).toEqual(deleted);
  } finally {runtime.dispose();}
});
