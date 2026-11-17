import {expect, it, vi} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {loadWorkbookRuntime, type WorkbookCommand} from "../index";

async function verify(kind: "cell" | "rules", axis: "row" | "column") {
  const runtime = new WorkbookRuntime({rows: 8, cols: 8}, () => {}), sheetId = "sheet-1";
  const commit = async (command: WorkbookCommand) => {
    const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed"); return result;
  };
  const cell = {row: 1, col: 1}, deletion = {start: cell, end: cell}, partial = {start: {row: 0, col: 0}, end: {row: 2, col: 1}};
  try {
    if (kind === "cell") {
      await commit({kind: "cells.write", sheetId, writes: [{...cell, input: "=SUM(A1:B3)"},
        {...(axis === "row" ? {row: 2, col: 1} : {row: 1, col: 2}), input: "survivor"}]});
      await commit({kind: "cells.annotate", sheetId, writes: [{...cell, hyperlink: {kind: "range", sheetId, range: partial}}]});
    } else {
      await commit({kind: "conditionalFormat.create", sheetId, definition: {ranges: [deletion], condition: {type: "formula", formula: "=SUM(A1:B3)>0"}, format: {bold: true}}});
      for (const condition of [{kind: "list" as const, source: {kind: "reference" as const, formula: "=$B$2:$C$3"}, formulaAnchor: {row: 0, col: 0}},
        {kind: "customFormula" as const, formula: "=SUM(A1:B3)>0", formulaAnchor: cell}])
        await commit({kind: "dataValidation.create", sheetId, definition: {ranges: [deletion], condition, allowBlank: true, invalidBehavior: "reject"}});
    }
    if (kind === "rules") {expect(runtime.snapshot().sheet(sheetId).conditionalFormats).toHaveLength(1); expect(runtime.snapshot().sheet(sheetId).dataValidationRules).toHaveLength(2);}
    const before = runtime.snapshot(), original = before.document(), listener = vi.fn(), unsubscribe = runtime.subscribe(listener);
    const result = await commit({kind: "range.shiftCells", sheetId, operation: "delete", axis, range: deletion});
    unsubscribe(); if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot(), deleted = after.document();
    if (kind === "cell") {
      expect(after.cell(sheetId, cell)).toMatchObject({input: "survivor"}); expect(after.cell(sheetId, cell)?.hyperlink).toBeUndefined();
    } else {
      expect(after.sheet(sheetId).conditionalFormats).toEqual([]); expect(after.sheet(sheetId).dataValidationRules).toEqual([]);
    }
    expect(listener).toHaveBeenCalledTimes(1); expect(after.revision).toBe(before.revision + 1);
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(original);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(deleted);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(deleted)), {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {expect(loaded.runtime.snapshot().document()).toEqual(deleted);} finally {loaded.runtime.dispose();}
    expect(before.document()).toEqual(original); expect(after.document()).toEqual(deleted);
  } finally {runtime.dispose();}
}
it.each(["row", "column"] as const)("ignores doomed formula and hyperlink partial references on %s deletion", async axis => {await verify("cell", axis);});
it.each(["row", "column"] as const)("removes doomed CF and both validation rule kinds on %s deletion", async axis => {await verify("rules", axis);});
