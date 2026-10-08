import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1", tableId = "table-1";
it.each([0, 2])("includes a targeted insertion at table boundary %i while shifting outside worksheet columns", async index => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 8}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "Product"}, {row: 1, col: 2, input: "Qty"},
      {row: 2, col: 1, input: "Tea"}, {row: 2, col: 2, input: "2"}, {row: 7, col: 3, input: "outside"}, {row: 7, col: 4, input: "=D8"}]});
    await runtime.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 1, col: 1}, end: {row: 2, col: 2}});
    const before = runtime.snapshot(), columns = before.tables[tableId].columns;
    const result = await runtime.execute({kind: "table.spliceColumns", tableId, operation: "insert", index, count: 1});
    expect(result.status).toBe("committed");
    const table = runtime.snapshot().tables[tableId];
    expect(table.range).toEqual({start: {row: 1, col: 1}, end: {row: 2, col: 3}});
    expect(table.columns.map(column => column.name)).toEqual(index === 0 ? ["Column1", "Product", "Qty"] : ["Product", "Qty", "Column3"]);
    expect(table.columns.filter((_, at) => at !== index).map(column => column.id)).toEqual(columns.map(column => column.id));
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1 + index})?.input).toBe(`Column${index + 1}`);
    expect(runtime.snapshot().cell(sheetId, {row: 7, col: 4})?.input).toBe("outside");
    expect(runtime.snapshot().cell(sheetId, {row: 7, col: 5})?.input).toBe("=E8");
    if (result.status !== "committed") throw Error("Expected commit");
    const after = runtime.snapshot().document();
    const loaded = loadWorkbookRuntime(after, {}, () => {});
    expect(loaded.status).toBe("loaded"); if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(after); loaded.runtime.dispose();}
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});
it("clamps targeted deletion to the table boundary and rejects removal of every column", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 8}, () => {});
  try {
    await runtime.execute({kind: "table.create", sheetId, start: {row: 0, col: 1}, end: {row: 2, col: 3}});
    const before = runtime.snapshot();
    expect((await runtime.execute({kind: "table.spliceColumns", tableId, operation: "delete", index: 0, count: 100})).status).toBe("rejected");
    expect(runtime.snapshot()).toBe(before);
    expect((await runtime.execute({kind: "table.spliceColumns", tableId, operation: "delete", index: 1, count: 100})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].columns).toHaveLength(1);
    expect(runtime.snapshot().tables[tableId].range).toEqual({start: {row: 0, col: 1}, end: {row: 2, col: 1}});
    const last = runtime.snapshot();
    for (const [operation, index, count] of [["insert", -1, 1], ["insert", 2, 1], ["delete", 1, 1], ["delete", 0, 1], ["insert", 0, 0]] as const)
      expect((await runtime.execute({kind: "table.spliceColumns", tableId, operation, index, count})).status).toBe("rejected");
    expect(runtime.snapshot()).toBe(last);
  } finally {runtime.dispose();}
});
it("rejects targeted table definition edits on protected worksheets even with structural permissions", async () => {
  const {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} = await import("@msheet/core/protection");
  const runtime = createWorkbookRuntime({rows: 10, cols: 8}, () => {});
  try {
    await runtime.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}});
    expect((await runtime.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, insertColumns: true, deleteColumns: true}}})).status).toBe("committed");
    const before = runtime.snapshot();
    for (const operation of ["insert", "delete"] as const)
      expect(await runtime.execute({kind: "table.spliceColumns", tableId, operation, index: 0, count: 1})).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
