import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
const sheetId = "sheet-1", tableId = "table-1";
it.each([false, true])("appends body rows with totals=%s while projecting outside cells and formulas", async totals => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 8, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    await runtime.execute({kind: "cells.editMany", sheetId, writes: [
      {row: 1, col: 1, input: "Qty"}, {row: 1, col: 2, input: "Amount"}, {row: 2, col: 1, input: "3"},
      {row: 7, col: 5, input: "outside"}, {row: 7, col: 6, input: "=F8"},
    ]});
    await runtime.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 1, col: 1}, end: {row: 2, col: 2}});
    await runtime.execute({kind: "cells.edit", sheetId, row: 2, col: 2, input: "=[@Qty]*2"});
    if (totals) {
      await runtime.execute({kind: "table.setTotalsVisible", tableId, visible: true});
      await runtime.execute({kind: "table.setColumnTotal", tableId, columnId: runtime.snapshot().tables[tableId].columns[1].id, total: {kind: "aggregate", function: "sum"}});
    }
    expect((await runtime.execute({kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria: {1: {type: "greaterThan", value: 0}}})).status).toBe("committed");
    const before = runtime.snapshot();
    let publications = 0; runtime.subscribe(() => publications++);
    const result = await runtime.execute({kind: "table.spliceRows", tableId, operation: "insert", index: 1, count: 2});
    expect(result.status).toBe("committed"); expect(publications).toBe(1);
    expect(runtime.snapshot().tables[tableId]).toMatchObject({range: {start: {row: 1, col: 1}, end: {row: totals ? 5 : 4, col: 2}}, hasHeaders: true});
    expect(runtime.snapshot().tables[tableId].columns.map(c => c.id)).toEqual(before.tables[tableId].columns.map(c => c.id));
    for (const row of [3, 4]) {
      expect(runtime.snapshot().cell(sheetId, {row, col: 1})).toBeUndefined();
      expect(runtime.snapshot().cell(sheetId, {row, col: 2})).toMatchObject({input: "=[@Qty]*2", value: {kind: "number", value: 0}});
    }
    expect(runtime.snapshot().cell(sheetId, {row: 9, col: 5})?.input).toBe("outside");
    expect(runtime.snapshot().cell(sheetId, {row: 9, col: 6})?.input).toBe("=F10");
    expect(runtime.snapshot().document().results.filteredRows[sheetId]).toEqual({3: true, 4: true});
    if (totals) expect(runtime.snapshot().cell(sheetId, {row: 5, col: 2})).toMatchObject({input: "=SUBTOTAL(109,Sales[Amount])", value: {kind: "number", value: 6}});
    const after = runtime.snapshot().document();
    const loaded = loadWorkbookRuntime(after, {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(after); loaded.runtime.dispose();}
    if (result.status !== "committed") throw Error("Expected commit");
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});
it("includes leading insertion in headerless tables and rejects deleting the complete headerless table", async () => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 8}, () => {});
  try {
    await runtime.execute({kind: "cells.edit", sheetId, row: 1, col: 1, input: "Tea"});
    await runtime.execute({kind: "table.create", sheetId, start: {row: 1, col: 1}, end: {row: 2, col: 2}, hasHeaders: false});
    expect((await runtime.execute({kind: "table.spliceRows", tableId, operation: "insert", index: 0, count: 1})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId]).toMatchObject({range: {start: {row: 1, col: 1}, end: {row: 3, col: 2}}, hasHeaders: false});
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 1})?.input).toBe("Tea");
    const before = runtime.snapshot();
    expect((await runtime.execute({kind: "table.spliceRows", tableId, operation: "delete", index: 0, count: 100})).status).toBe("rejected");
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it.each([false, true])("clamps deletion to the body and permits re-populating an empty body with totals=%s", async totals => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 8}, () => {});
  try {
    await runtime.execute({kind: "table.create", sheetId, start: {row: 1, col: 1}, end: {row: 3, col: 2}});
    if (totals) await runtime.execute({kind: "table.setTotalsVisible", tableId, visible: true});
    expect((await runtime.execute({kind: "table.spliceRows", tableId, operation: "delete", index: 0, count: 100})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId]).toMatchObject({range: {start: {row: 1, col: 1}, end: {row: totals ? 2 : 1, col: 2}}, hasHeaders: true});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.input).toBe("Column1");
    if (totals) expect(runtime.snapshot().cell(sheetId, {row: 2, col: 1})?.input).toBe("Total");
    const empty = runtime.snapshot();
    for (const [operation, index, count] of [["delete", 0, 1], ["insert", -1, 1], ["insert", 1, 1], ["insert", 0, 0], ["insert", 0, 1.5]] as const)
      expect((await runtime.execute({kind: "table.spliceRows", tableId, operation, index, count})).status).toBe("rejected");
    expect(runtime.snapshot()).toBe(empty);
    expect((await runtime.execute({kind: "table.spliceRows", tableId, operation: "insert", index: 0, count: 1})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].range.end.row).toBe(totals ? 3 : 2);
  } finally {runtime.dispose();}
});
it("protects table row definitions even when worksheet row insertion and deletion are allowed", async () => {
  const runtime = createWorkbookRuntime({rows: 12, cols: 8}, () => {});
  try {
    await runtime.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}});
    await runtime.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, insertRows: true, deleteRows: true}}});
    const before = runtime.snapshot();
    for (const operation of ["insert", "delete"] as const)
      expect(await runtime.execute({kind: "table.spliceRows", tableId, operation, index: 0, count: 1})).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
