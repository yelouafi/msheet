import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {RuntimeWorkbookXlsxAdapter} from "../runtime";

it.each(["range", "table"] as const)("reports automatic %s Pivot refresh becoming manual without changing retained values", async kind => {
  const runtime = createWorkbookRuntime({}, error => {throw error;}), sheetId = "sheet-1";
  async function commit(command: WorkbookCommand) {expect(await runtime.execute(command)).toMatchObject({status: "committed"});}
  try {
    await commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "10"}]});
    if (kind === "table") await commit({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 0}});
    const table = Object.values(runtime.snapshot().tables)[0];
    await commit({kind: "pivot.create", name: "Report", sheetId, anchor: {row: 0, col: 5},
      source: kind === "range" ? {kind, sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "onSourceChange"}
        : {kind, tableId: table.id, refreshPolicy: "onSourceChange"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [
        {id: "sum", caption: "Total", sourceFieldId: kind === "range" ? "amount" : table.columns[0].id, summarizeBy: "sum"}]}});
    await commit({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "20"}]});
    const before = runtime.snapshot(), source = before.document(), adapter = new RuntimeWorkbookXlsxAdapter({});
    const exported = await adapter.export(source), imported = await adapter.import(exported.bytes);
    expect(exported.diagnostics).toContainEqual({severity: "warning", code: "pivot-tables", sheetName: "Sheet1",
      message: "Automatic PivotTable refresh on source changes is not retained in XLSX."});
    expect(imported.diagnostics).toEqual([]);
    expect(Object.values(imported.document.pivotSources)[0].refreshPolicy).toBe("manual");
    const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded"); if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 1, col: 6})?.value).toEqual({kind: "number", value: 20});
      expect(await loaded.runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "30"}]})).toMatchObject({status: "committed"});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 1, col: 6})?.value).toEqual({kind: "number", value: 20});
      expect(await loaded.runtime.execute({kind: "pivot.refresh", pivotIds: Object.keys(imported.document.pivotTables)})).toMatchObject({status: "committed"});
      expect(loaded.runtime.snapshot().cell(sheetId, {row: 1, col: 6})?.value).toEqual({kind: "number", value: 30});
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot()).toBe(before); expect(before.document()).toEqual(source);
  } finally {runtime.dispose();}
});
