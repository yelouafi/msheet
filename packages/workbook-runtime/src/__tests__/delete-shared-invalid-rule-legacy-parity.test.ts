import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";

it.each(["conditional-format", "data-validation"] as const)("invalidates a shared %s rule when both table contexts lack its column", async kind => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 8}, () => {}), sheetId = "sheet-1";
  const commit = async (command: WorkbookCommand) => {
    const result = await runtime.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed"); return result;
  };
  try {
    for (const [row, headers, name] of [[1, ["First", "Removed", "Last"], "T"], [4, ["First", "Other", "Last"], "U"]] as const) {
      await commit({kind: "cells.write", sheetId, writes: headers.map((input, index) => ({row, col: index + 1, input}))});
      await commit({kind: "table.create", sheetId, name, start: {row, col: 1}, end: {row: row + 1, col: 3}});
    }
    const ranges = [2, 5].map(row => ({start: {row, col: 1}, end: {row, col: 3}}));
    await commit(kind === "conditional-format" ? {kind: "conditionalFormat.create", sheetId, definition: {
      ranges, condition: {type: "formula", formula: "=[@Removed]>0"}, format: {bold: true}}}
      : {kind: "dataValidation.create", sheetId, definition: {ranges, condition: {kind: "customFormula", formula: "=[@Removed]>0", formulaAnchor: ranges[0].start}, allowBlank: true, invalidBehavior: "reject"}});
    const before = runtime.snapshot(), original = before.document();
    const query = {sheetId, axis: "column" as const, operation: "delete" as const, range: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}};
    expect((await runtime.checkCellShift(query)).status).toBe("available"); expect(runtime.snapshot()).toBe(before);
    const result = await commit({kind: "range.shiftCells", ...query});
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot(), deleted = after.document();
    const rule = kind === "conditional-format" ? after.sheet(sheetId).conditionalFormats![0] : after.sheet(sheetId).dataValidationRules![0];
    expect(rule.condition).toMatchObject(kind === "conditional-format" ? {type: "formula", formula: "=#REF!>0"} : {kind: "customFormula", formula: "=#REF!>0"});
    expect(rule.ranges).toEqual([{start: {row: 2, col: 1}, end: {row: 2, col: 2}}, ranges[1]]);
    expect(after.tables["table-1"].columns.map(column => column.name)).toEqual(["First", "Last"]);
    expect(after.tables["table-2"].columns.map(column => column.name)).toEqual(["First", "Other", "Last"]);
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(original);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(deleted);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(deleted)), {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    const noRevival = async (target: WorkbookRuntime) => {
      expect((await target.execute({kind: "cells.write", sheetId, writes: [{row: 4, col: 2, input: "Removed"}, {row: 5, col: 2, input: "2"}]})).status).toBe("committed");
      if (kind === "conditional-format")
        for (const col of [1, 2, 3]) expect(target.snapshot().format(sheetId, {row: 5, col}).format?.bold).not.toBe(true);
      else expect((await target.execute({kind: "cells.write", sheetId, writes: [{row: 5, col: 2, input: "-1"}]})).status).toBe("committed");
    };
    try {expect(loaded.runtime.snapshot().document()).toEqual(deleted); await noRevival(loaded.runtime);} finally {loaded.runtime.dispose();}
    await noRevival(runtime);
    expect(before.document()).toEqual(original); expect(after.document()).toEqual(deleted);
  } finally {runtime.dispose();}
});
