import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

async function verify(mode: "fixed" | "table" | "column", axis: "row" | "column") {
  const seed = createWorkbookRuntime({rows: 8, cols: 8}, () => {}), sheetId = "sheet-1";
  const commit = async (command: WorkbookCommand) => {
    const result = await seed.execute(command); expect(result.status, JSON.stringify(result)).toBe("committed");
  };
  let document, columnId = "", columnIds: string[] = [];
  try {
    for (const [row, name] of (mode === "fixed" ? [[1, "T"], [4, "U"]] : [[1, "T"]]) as [number, string][]) {
      const headers = mode === "table" ? ["First", "Second"] : ["First", "Removed", "Last"];
      await commit({kind: "cells.write", sheetId, writes: headers.map((input, index) => ({row, col: index + 1, input}))});
      await commit({kind: "table.create", sheetId, name, start: {row, col: 1}, end: {row: row + 1, col: headers.length}});
    }
    columnIds = seed.snapshot().tables["table-1"].columns.map(column => column.id);
    columnId = columnIds[mode === "fixed" ? 2 : mode === "column" ? 1 : 0];
    const formula = mode === "fixed" ? "=[@Removed]+T[Removed]" : "=SUM(A1:B3)";
    // Initialize matching follower cells through the public command before
    // adding the original hidden sum/custom-formula total metadata.
    await commit({kind: "table.setColumnFormula", tableId: "table-1", columnId, formula, overridePolicy: "replace"});
    if (mode === "fixed") {
      await commit({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "=[@Removed]+T[Removed]+[@Removed]"}, {row: 0, col: 0, input: formula}]});
      await commit({kind: "name.setFormula", name: "DynamicImplicit", sheetId, baseCell: {row: 0, col: 0}, refersTo: formula});
    }
    document = JSON.parse(JSON.stringify(seed.snapshot().document()));
    document.tables["table-1"].columns.find((column: {id: string}) => column.id === columnId).total = {function: "sum", customFormula: formula};
  } finally {seed.dispose();}
  const loaded = loadWorkbookRuntime(document, {}, () => {});
  expect(loaded.status, JSON.stringify(loaded)).toBe("loaded"); if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  const runtime = loaded.runtime;
  try {
    const before = runtime.snapshot(), original = before.document(), listener = vi.fn(), unsubscribe = runtime.subscribe(listener);
    const result = await runtime.execute({kind: "range.shiftCells", sheetId, operation: "delete", axis,
      range: mode === "table" ? {start: {row: 1, col: 1}, end: {row: 2, col: 2}} : {start: {row: 1, col: 2}, end: {row: 2, col: 2}}});
    unsubscribe(); expect(result.status, JSON.stringify(result)).toBe("committed"); if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot(), deleted = after.document();
    if (mode === "table") expect(after.tables["table-1"]).toBeUndefined();
    else {
      expect(after.tables["table-1"].columns.map(column => column.id)).toEqual([columnIds[0], columnIds[2]]);
      expect(after.tables["table-1"].columns.some(column => column.id === columnIds[1])).toBe(false);
      if (mode === "fixed") {
        expect(after.cellEditorInput(sheetId, {row: 2, col: 1})).toBe("=#REF!+#REF!+#REF!");
        expect(after.cellEditorInput(sheetId, {row: 2, col: 2})).toBe("=#REF!+#REF!");
        expect(after.cellEditorInput(sheetId, {row: 0, col: 0})).toBe("=[@Removed]+#REF!");
        expect(Object.values(deleted.namedRanges).find(name => name.name === "DynamicImplicit")?.refersTo).toBe("=[@Removed]+#REF!");
        expect(after.tables["table-1"].columns.find(column => column.id === columnId)).toMatchObject({
          calculatedFormula: "=#REF!+#REF!", total: {function: "sum", customFormula: "=#REF!+#REF!"}});
        expect(after.tables["table-2"].columns.map(column => column.name)).toEqual(["First", "Removed", "Last"]);
      }
    }
    expect(listener).toHaveBeenCalledTimes(1); expect(after.revision).toBe(before.revision + 1);
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(original);
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(deleted);
    const reopened = loadWorkbookRuntime(JSON.parse(JSON.stringify(deleted)), {}, () => {});
    expect(reopened.status).toBe("loaded"); if (reopened.status !== "loaded") throw Error(JSON.stringify(reopened));
    try {expect(reopened.runtime.snapshot().document()).toEqual(deleted);} finally {reopened.runtime.dispose();}
    expect(before.document()).toEqual(original); expect(after.document()).toEqual(deleted);
  } finally {runtime.dispose();}
}
it("keeps implicit cell and calculated-table contexts fixed while named and outside-cell references stay dynamic", async () => {await verify("fixed", "column");});
it.each(["row", "column"] as const)("ignores partial calculated and custom-total formulas when the whole table is deleted on %s", async axis => {await verify("table", axis);});
it("ignores partial calculated and custom-total formulas owned only by the removed column", async () => {await verify("column", "column");});
