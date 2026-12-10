import {readSheetFilteredRows} from "@msheet/workbook-runtime";
import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

it("preserves active table predicates when their filter buttons are hidden", async () => {
  const runtime = createWorkbookRuntime({}, error => {throw error;}), sheetId = "sheet-1";
  async function commit(command: WorkbookCommand) {expect(await runtime.execute(command)).toMatchObject({status: "committed"});}
  try {
    await commit({kind: "cells.write", sheetId, writes: [["Region", "Amount"], ["East", "10"], ["West", "20"]]
      .flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))});
    await commit({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
    await commit({kind: "filter.set", target: {kind: "table", sheetId, tableId: "table-1"}, criteria: {0: {type: "equals", value: "East"}}});
    await commit({kind: "table.setStyle", tableId: "table-1", options: {showFilterButtons: false}});
    const before = runtime.snapshot(), source = before.document(), adapter = new RuntimeWorkbookXlsxAdapter({});
    expect(source.tables["table-1"].filter?.criteria).toEqual({0: {type: "equals", value: "East"}});
    const exported = await adapter.export(source), imported = await adapter.import(exported.bytes);
    expect(exported.diagnostics).toEqual([]); expect(imported.diagnostics).toEqual([]);
    const table = Object.values(imported.document.tables)[0];
    expect(table.style?.showFilterButtons).toBe(false);
    expect(table.filter?.criteria).toEqual(source.tables["table-1"].filter?.criteria);
    const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(readSheetFilteredRows(source, sheetId)[2]).toBe(true);
      expect(readSheetFilteredRows(imported.document, sheetId)).toEqual(readSheetFilteredRows(source, sheetId));
      expect(await loaded.runtime.execute({kind: "table.setStyle", tableId: table.id, options: {showFilterButtons: true}})).toMatchObject({status: "committed"});
      expect(loaded.runtime.snapshot().document().tables[table.id].filter?.criteria).toEqual(table.filter?.criteria);
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot()).toBe(before); expect(before.document()).toEqual(source);
  } finally {runtime.dispose();}
});
