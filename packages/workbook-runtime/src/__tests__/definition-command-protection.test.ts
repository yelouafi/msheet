import { expect, it } from "vitest";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults } from "@msheet/core/protection";
import { createWorkbookRuntime, loadWorkbookRuntime, type SingleWorkbookCommand } from "../index";
const sheetId = "sheet-1", tableId = "table-1";
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "1"}]});
  await runtime.execute({kind: "table.create", sheetId, name: "Data", start: {row: 0, col: 0}, end: {row: 2, col: 0}});
  await runtime.execute({kind: "cells.format", sheetId, writes: [0, 1, 2].map(row => ({row, col: 0, format: {locked: false}}))});
  const doc = JSON.parse(JSON.stringify(runtime.snapshot().document()));
  // Broad presentation permissions still do not grant definition authority.
  doc.sheets[sheetId].protection = {permissions: Object.fromEntries(Object.keys(defaults).map(key => [key, true]))};
  const loaded = loadWorkbookRuntime(doc, {}, () => {});
  if (loaded.status !== "loaded") throw new Error("Expected protected load");
  return loaded.runtime;
}

it("blocks table definition commands while preserving ordinary unlocked body edits", async () => {
  const runtime = await fixture(), before = runtime.snapshot(), columnId = before.tables[tableId].columns[0].id;
  const commands: SingleWorkbookCommand[] = [
    {kind: "table.create", sheetId, start: {row: 5, col: 0}, end: {row: 6, col: 0}},
    {kind: "table.convertToRange", tableId, hiddenHeaderPolicy: "reveal"},
    {kind: "table.delete", tableIds: [tableId]}, {kind: "table.rename", tableId, name: "Renamed"},
    {kind: "table.setStyle", tableId, options: {showHeaderRow: false}},
    {kind: "table.resizeRows", tableId, bodyRows: 3, newRowsPolicy: "preserve", totalsContentPolicy: "reject"},
    {kind: "table.resizeColumns", tableId, columns: 2, totalsContentPolicy: "reject"},
    {kind: "table.setTotalsVisible", tableId, visible: true},
    {kind: "table.setColumnTotal", tableId, columnId, total: {kind: "aggregate", function: "sum"}},
    {kind: "table.setColumnFormula", tableId, columnId, formula: "=1", overridePolicy: "replace"},
  ];
  for (const command of commands) {
    expect(await runtime.execute(command)).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before);
  }
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "2"}]})).status).toBe("committed");
});

it("prevents an unlocked header write from bypassing table definition protection", async () => {
  const runtime = await fixture(), before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "99"}]},
    {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Renamed"}]},
  ]})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
});

it("blocks validation and conditional-format rule authoring on protected sheets", async () => {
  const runtime = await fixture(), before = runtime.snapshot();
  const commands: SingleWorkbookCommand[] = [
    {kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 1, col: 0}, end: {row: 2, col: 0}}], condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "reject"}},
    {kind: "dataValidation.remove", sheetId, ruleIds: []},
    {kind: "dataValidation.update", sheetId, ruleId: "rule-1", definition: {ranges: [{start: {row: 1, col: 0}, end: {row: 2, col: 0}}], condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "reject"}},
    {kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: {row: 1, col: 0}, end: {row: 2, col: 0}}], condition: {type: "formula", formula: "=A1>0"}, format: {bold: true}}},
    {kind: "conditionalFormat.update", sheetId, ruleId: "rule-1", definition: {ranges: [{start: {row: 1, col: 0}, end: {row: 2, col: 0}}], condition: {type: "formula", formula: "=A1>0"}, format: {bold: true}}},
    {kind: "conditionalFormat.remove", sheetId, ruleIds: []},
    {kind: "conditionalFormat.reorder", sheetId, ruleIds: []},
    {kind: "conditionalFormat.clearRanges", sheetId, ranges: []},
  ];
  for (const command of commands) {
    expect(await runtime.execute(command)).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before);
  }
});
