import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "@msheet/workbook-runtime";
import {readXlsx} from "@msheet/xlsx";
import {serializeRuntimeXlsxWorkbook, parseRuntimeXlsxWorkbook} from "../runtime";
import {parseXlsxWorkbook} from "../index";

it.each(["insert", "delete"] as const)("keeps manual Pivot refresh columns aligned with retained records after %s", async operation => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 12}, error => {throw error;});
  async function commit(command: WorkbookCommand) {const result = await runtime.execute(command); expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});}
  try {
    await commit({kind: "cells.write", sheetId: "sheet-1", writes: [["Region", "Unused", "Amount"], ["East", "x", "10"], ["West", "y", "20"]].flatMap((values, row) => values.map((input, col) => ({row, col, input})))});
    await commit({kind: "sheet.create", name: "Report"});
    await commit({kind: "pivot.create", name: "Totals", sheetId: "sheet-2", anchor: {row: 0, col: 0},
      source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 2, col: 2}}, fieldIds: ["region", "unused", "amount"], refreshPolicy: "manual"},
      definition: {rowFieldIds: [], columnFieldIds: [], filters: [], repeatItemLabels: false, measures: [{id: "sum", caption: "Total", sourceFieldId: "amount", summarizeBy: "sum"}]}});
    await commit({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 2, input: "99"}]});
    await commit({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "column", operation, index: 1, count: 1});
    const before = runtime.snapshot(), document = before.document();
    const exported = await serializeRuntimeXlsxWorkbook(document);
    expect(exported.warnings).toEqual(operation === "insert" ? [{code: "pivot-tables", message: "A new Pivot source column with an empty, invalid or duplicate header uses a generated cache field name. Source cells and retained report values are unchanged.", sheetName: "Report"}] : []);
    const parsed = await parseXlsxWorkbook(exported.bytes), pivot = Object.values(parsed.document.pivotTables!)[0];
    expect(parsed.document.pivotSources![pivot.sourceId]).toMatchObject({kind: "range", range: {start: {row: 0, col: 0}, end: {row: 2, col: operation === "insert" ? 3 : 1}}});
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
      if (operation === "insert") expect(loaded.runtime.snapshot().cell("sheet-1", {row: 0, col: 1})?.value ?? null).toBeNull();
      if (operation === "insert") expect(await loaded.runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "Added"}]})).toMatchObject({status: "committed"});
      expect(await loaded.runtime.execute({kind: "pivot.refresh", pivotIds: Object.keys(imported.document.pivotTables)})).toMatchObject({status: "committed"});
      expect(loaded.runtime.snapshot().cell("sheet-2", {row: 1, col: 1})?.value).toEqual({kind: "number", value: 119});
    } finally {loaded.runtime.dispose();}
    expect(runtime.snapshot()).toBe(before); expect(runtime.snapshot().document()).toEqual(document);
  } finally {runtime.dispose();}
});

it("keeps a new numeric source header canonical in exported pivot cache fields", async () => {
 const runtime = createWorkbookRuntime({rows: 20, cols: 12}, error => {throw error;});
 try {
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
   {row: 0, col: 0, input: "Region"}, {row: 0, col: 1, input: "Amount"},
   {row: 1, col: 0, input: "East"}, {row: 1, col: 1, input: "10"},
  ]})).toMatchObject({status: "committed"});
  expect(await runtime.execute({kind: "pivot.create", name: "Totals", sheetId: "sheet-1", anchor: {row: 5, col: 5},
   source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, fieldIds: ["region", "amount"], refreshPolicy: "manual"},
   definition: {rowFieldIds: [], columnFieldIds: [], filters: [], repeatItemLabels: false, measures: [{id: "sum", caption: "Total", sourceFieldId: "amount", summarizeBy: "sum"}]}})).toMatchObject({status: "committed"});
  expect(await runtime.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "column", operation: "insert", index: 1, count: 1})).toMatchObject({status: "committed"});
  expect(await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "1E20"}]})).toMatchObject({status: "committed"});
  const exported = await serializeRuntimeXlsxWorkbook(runtime.snapshot().document());
  expect(exported.warnings).toEqual([]);
  const raw = await readXlsx(exported.bytes);
  expect(raw.workbook.pivotCaches).toHaveLength(1);
  expect(raw.workbook.pivotCaches![0].fields).toHaveLength(3);
  expect(raw.workbook.pivotCaches![0].fields.map(field => field.name)).toEqual(["Region", "1e20", "Amount"]);
 } finally {runtime.dispose();}
});
