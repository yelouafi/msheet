import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

it.each(["row", "column"] as const)("invalidates every original durable formula owner when deleting a table along %s", async axis => {
  const seed = createWorkbookRuntime({rows: 8, cols: 8}, () => {}), sheetId = "sheet-1", ownerId = "sheet-2";
  const range = (row: number, col: number) => ({start: {row, col}, end: {row, col}});
  const commit = async (command: WorkbookCommand) => {
    const result = await seed.execute(command);
    expect(result.status, JSON.stringify(result)).toBe("committed");
  };
  try {
    await commit({kind: "sheet.create", name: "Sheet2"});
    await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "H"}, {row: 2, col: 1, input: "1"}]});
    await commit({kind: "table.create", sheetId, name: "T", start: {row: 1, col: 1}, end: {row: 2, col: 1}});
    await commit({kind: "cells.write", sheetId: ownerId, writes: [{row: 0, col: 0, input: "=T[H]"},
      {row: 0, col: 1, input: "=T[#All]"}, {row: 0, col: 2, input: "Derived"}, {row: 1, col: 2, input: "=T[H]"}]});
    await commit({kind: "name.setFormula", name: "TableFormulaOwner", sheetId: ownerId, baseCell: {row: 0, col: 0}, refersTo: "=T[H]"});
    await commit({kind: "conditionalFormat.create", sheetId: ownerId, definition: {
      ranges: [range(1, 0)], condition: {type: "formula", formula: "=T[H]>0"}, format: {bold: true}}});
    await commit({kind: "dataValidation.create", sheetId: ownerId, definition: {
      ranges: [range(2, 0)], condition: {kind: "customFormula", formula: "=T[H]>0", formulaAnchor: {row: 2, col: 0}}, allowBlank: true, invalidBehavior: "reject"}});
    await commit({kind: "dataValidation.create", sheetId: ownerId, definition: {
      ranges: [range(3, 0)], condition: {kind: "number", mode: "wholeNumber", operator: "greaterThan", operand: {kind: "formula", formula: "=T[H]"}, formulaAnchor: {row: 3, col: 0}}, allowBlank: true, invalidBehavior: "reject"}});
    await commit({kind: "table.create", sheetId: ownerId, name: "FormulaOwners", start: {row: 0, col: 2}, end: {row: 1, col: 2}});
    // Preserve the original custom-total metadata, including its sum function.
    // Detached validated loading replaces the old unsafe live-kernel mutation.
    const document = JSON.parse(JSON.stringify(seed.snapshot().document()));
    const column = document.tables["table-2"].columns[0];
    column.calculatedFormula = "=T[H]"; delete column.calculatedFormulaOverrides;
    column.total = {function: "sum", customFormula: "=T[H]"};
    const loaded = loadWorkbookRuntime(document, {}, () => {});
    expect(loaded.status, JSON.stringify(loaded)).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    const runtime = loaded.runtime;
    try {
      const before = runtime.snapshot(), original = before.document(), listener = vi.fn(), unsubscribe = runtime.subscribe(listener);
      try {
        const result = await runtime.execute({kind: "range.shiftCells", sheetId, axis, operation: "delete",
          range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}});
        expect(result.status, JSON.stringify(result)).toBe("committed");
        if (result.status !== "committed") throw Error(JSON.stringify(result));
        const after = runtime.snapshot(), deleted = after.document();
        expect(listener).toHaveBeenCalledTimes(1);
        expect(after.revision).toBe(before.revision + 1);
        expect(after.tables["table-1"]).toBeUndefined();
        for (const cell of [{row: 0, col: 0}, {row: 0, col: 1}, {row: 1, col: 2}])
          expect(after.cellEditorInput(ownerId, cell)).toBe("=#REF!");
        expect(Object.values(deleted.namedRanges).find(name => name.name === "TableFormulaOwner")?.refersTo).toBe("=#REF!");
        expect(after.sheet(ownerId).conditionalFormats![0].condition).toEqual({type: "formula", formula: "=#REF!>0"});
        expect(after.dataValidation(ownerId, {row: 2, col: 0})!.rule.condition).toMatchObject({kind: "customFormula", formula: "=#REF!>0"});
        expect(after.dataValidation(ownerId, {row: 3, col: 0})!.rule.condition).toMatchObject({kind: "number", operand: {kind: "formula", formula: "=#REF!"}});
        expect(after.tables["table-2"].columns[0]).toMatchObject({calculatedFormula: "=#REF!", total: {function: "sum", customFormula: "=#REF!"}});
        expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
        expect(runtime.snapshot().document()).toEqual(original);
        expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
        expect(runtime.snapshot().document()).toEqual(deleted);
        const reopened = loadWorkbookRuntime(JSON.parse(JSON.stringify(deleted)), {}, () => {});
        expect(reopened.status).toBe("loaded");
        if (reopened.status !== "loaded") throw Error(JSON.stringify(reopened));
        try {expect(reopened.runtime.snapshot().document()).toEqual(deleted);} finally {reopened.runtime.dispose();}
        expect(before.document()).toEqual(original); expect(after.document()).toEqual(deleted);
      } finally {unsubscribe();}
    } finally {runtime.dispose();}
  } finally {seed.dispose();}
});
