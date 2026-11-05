import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {readXlsx} from "@msheet/xlsx";
import {serializeRuntimeXlsxWorkbook, parseRuntimeXlsxWorkbook} from "../runtime";
import {parseXlsxWorkbook} from "../index";

it.each(["insert", "delete"] as const)("keeps table-backed manual Pivot refresh columns aligned with retained records after %s", async operation => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 12}, error => {throw error;});
  async function commit(command: WorkbookCommand) {const result = await runtime.execute(command); expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});}
  try {
    await commit({kind: "cells.write", sheetId: "sheet-1", writes: [["Region", "Unused", "Amount"], ["East", "x", "10"], ["West", "y", "20"]].flatMap((values, row) => values.map((input, col) => ({row, col, input})))});
    await commit({kind: "table.create", sheetId: "sheet-1", name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 2}});
    const table = Object.values(runtime.snapshot().tables)[0];
    await commit({kind: "sheet.create", name: "Report"});
    await commit({kind: "pivot.create", name: "Totals", sheetId: "sheet-2", anchor: {row: 0, col: 0},
      source: {kind: "table", tableId: table.id, refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], repeatItemLabels: false, measures: [{id: "sum", caption: "Total", sourceFieldId: table.columns[2].id, summarizeBy: "sum"}]}});
    await commit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 2, input: "99"}]});
    await commit({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "column", operation, index: 1, count: 1});
    const before = runtime.snapshot(), document = before.document();
    const exported = await serializeRuntimeXlsxWorkbook(document);
    expect(exported.warnings).toEqual([]);
    const parsed = await parseXlsxWorkbook(exported.bytes), pivot = Object.values(parsed.document.pivotTables!)[0];
    expect(parsed.document.pivotSources![pivot.sourceId]).toMatchObject({kind: "table"});
    const raw = await readXlsx(exported.bytes);
    expect(raw.workbook.pivotCaches![0].fields).toHaveLength(operation === "insert" ? 4 : 2);
    expect(raw.workbook.sheets.find(sheet => sheet.name === "Report")!.cells.find(cell => cell.row === 1 && cell.col === 1)?.value).toEqual({kind: "number", value: 30});
    const imported = await parseRuntimeXlsxWorkbook(exported.bytes, {}, {timeZoneOffsetMinutes: 0, time: 1000, randomSeed: 42});
    const loaded = loadWorkbookRuntime(imported.document, {}, error => {throw error;});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(imported.document);
      expect(loaded.runtime.snapshot().cell("sheet-2", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 30});

      if (operation === "insert") expect(await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "Added"}]})).toMatchObject({status: "committed"});
      expect(await loaded.runtime.execute({kind: "pivot.refresh", pivotIds: Object.keys(imported.document.pivotTables)})).toMatchObject({status: "committed"});
      expect(loaded.runtime.snapshot().cell("sheet-2", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 119});
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot()).toBe(before); expect(runtime.snapshot().document()).toEqual(document);
  } finally {runtime.dispose();}
});
