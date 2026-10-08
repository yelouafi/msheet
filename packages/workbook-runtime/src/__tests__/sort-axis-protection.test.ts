import { expect, it } from "vitest";
import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults } from "@msheet/core/protection";
import type { WorksheetProtectionPermissions } from "@msheet/core/types";
import { createWorkbookRuntime, loadWorkbookRuntime, type SingleWorkbookCommand } from "../index";
const sheetId = "sheet-1";
const sort: SingleWorkbookCommand = {kind: "range.sort", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, hasHeaders: true, keys: [{kind: "value", col: 0, order: "asc"}]};
async function fixture(permissions: Partial<WorksheetProtectionPermissions> = {}, unlocked = [1, 2], table = false) {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "2"}, {row: 2, col: 0, input: "1"}]});
  await runtime.execute({kind: "cells.format", sheetId, writes: unlocked.map(row => ({row, col: 0, format: {locked: false}}))});
  if (table) await runtime.execute({kind: "table.create", sheetId, name: "Data", start: {row: 0, col: 0}, end: {row: 2, col: 0}});
  const doc = JSON.parse(JSON.stringify(runtime.snapshot().document())); doc.sheets[sheetId].protection = {permissions: {...defaults, ...permissions}};
  const loaded = loadWorkbookRuntime(doc, {}, () => {});
  if (loaded.status !== "loaded") throw new Error("Expected protected load");
  return loaded.runtime;
}

it("requires sort permission and editable data cells while allowing a locked header", async () => {
  for (const runtime of [await fixture(), await fixture({sort: true}, [1])]) {
    const before = runtime.snapshot();
    expect(await runtime.execute(sort)).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before);
  }
  const runtime = await fixture({sort: true}), before = runtime.snapshot();
  const result = await runtime.execute(sort);
  expect(result.status).toBe("committed");
  expect(runtime.snapshot().document().sheets[sheetId].cells.find(cell => cell.row === 1)!.data.content).toMatchObject({value: {value: 1}});
  if (result.status !== "committed") throw new Error("Expected sort commit");
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
});

it("applies the same editable-body policy to table sorting", async () => {
  for (const unlocked of [[1], [1, 2]]) {
    const runtime = await fixture({sort: true}, unlocked, true);
    const result = await runtime.execute({kind: "table.sort", tableId: "table-1", keys: [{kind: "value", col: 0, order: "asc"}]});
    expect(result.status).toBe(unlocked.length === 2 ? "committed" : "rejected");
  }
});

it("enforces axis-specific permissions for both size and visibility and rolls back earlier batch edits", async () => {
  const runtime = await fixture({formatRows: true}), before = runtime.snapshot();
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.setDimensions", sheetId, axis: "row", writes: [{index: 0, size: 45}]},
    {kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 0, hidden: true}]},
  ]})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 0, hidden: true}]})).status).toBe("committed");
  expect((await runtime.execute({kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 0, size: 45}]})).status).toBe("rejected");
});
