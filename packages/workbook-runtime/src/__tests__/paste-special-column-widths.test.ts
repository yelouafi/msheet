import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {exportWorkbookRangeDocument, importWorkbookRangeDocument} from "../workbook-range-document";
const id = "sheet-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const options = {mode: "column-width" as const, operation: "add" as const, transpose: true, skipBlanks: true};
const widths = (runtime: WorkbookRuntime) => runtime.snapshot().document().sheets[id].columnWidths;

it("copies captured widths once, resets defaults, preserves gaps and cells, and restores exact history", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  await runtime.execute({kind: "sheet.setDimensions", sheetId: id, axis: "column", writes: [
    {index: 0, size: 144}, {index: 2, size: 234}, {index: 5, size: 80}, {index: 6, size: 90}, {index: 7, size: 100}, {index: 8, size: 110}]});
  const sources = [range(0, 0, 1, 1), range(3, 3)].map(area => runtime.snapshot().captureRange(id, area));
  await runtime.execute({kind: "sheet.setDimensions", sheetId: id, axis: "column", writes: [{index: 0, size: 200}]});
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 5, col: 5, input: "Keep"}]});
  const before = runtime.read().state; let published = 0; runtime.subscribe(() => published++);
  const result = await runtime.execute({kind: "range.pasteSpecial", sources, targetSheetId: id, targetRange: range(5, 5, 12, 12), options});
  expect(result.status).toBe("committed"); expect(published).toBe(1);
  expect(widths(runtime)).toEqual({0: 200, 2: 234, 5: 144, 7: 100});
  expect(runtime.read().state.document.sheets[id].cells).toBe(before.document.sheets[id].cells);
  const after = runtime.read().state;
  if (result.status !== "committed") throw new Error("Expected width paste");
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});

it("grows only columns and ignores destination merges and data validation", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  const source = runtime.snapshot().captureRange(id, range(0, 0, 0, 2));
  await runtime.execute({kind: "cells.merge", sheetId: id, range: range(5, 8, 5, 9), mode: "all", coveredContent: "discard"});
  await runtime.execute({kind: "dataValidation.create", sheetId: id, definition: {ranges: [range(5, 8)], condition: {kind: "boolean"}, allowBlank: false, invalidBehavior: "reject"}});
  const before = runtime.snapshot().document().sheets[id];
  expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(5, 8, 100, 100), options})).status).toBe("committed");
  const after = runtime.snapshot().document().sheets[id];
  expect(after.gridCols).toBe(11); expect(after.gridRows).toBe(10);
  expect(after.merges).toEqual(before.merges); expect(after.dataValidationRules).toEqual(before.dataValidationRules);
});

it("requires formatColumns permission and keeps failed batches atomic", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.setDimensions", sheetId: id, axis: "column", writes: [{index: 0, size: 160}]});
  const source = runtime.snapshot().captureRange(id, range(0, 0));
  await runtime.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: {...defaults}}});
  const before = runtime.snapshot();
  const command = {kind: "range.pasteSpecial" as const, sources: [source], targetSheetId: id, targetRange: range(2, 2), options};
  expect(await runtime.execute(command)).toMatchObject({status: "rejected", code: "worksheetProtected"}); expect(runtime.snapshot()).toBe(before);
  await runtime.execute({kind: "sheet.unprotect", sheetId: id});
  await runtime.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: {...defaults, formatColumns: true}}});
  const permitted = runtime.snapshot();
  expect((await runtime.execute({kind: "workbook.batch", commands: [command, {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "Denied"}]}]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(permitted);
  expect((await runtime.execute(command)).status).toBe("committed"); expect(widths(runtime)[2]).toBe(160);
});

it("accepts consistent shared columns and rejects conflicting or missing captured widths", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  const sources = [0, 2].map(row => runtime.snapshot().captureRange(id, range(row, 0)));
  const altered = JSON.parse(JSON.stringify(exportWorkbookRangeDocument(sources[1])));
  altered.sheet.columnWidths = {0: 150};
  const before = runtime.snapshot();
  const command = {kind: "range.pasteSpecial" as const, sources, targetSheetId: id, targetRange: range(3, 3), options};
  expect((await runtime.execute({...command, sources: [sources[0], importWorkbookRangeDocument(altered)]})).status).toBe("rejected");
  delete altered.sheet.columnWidths;
  expect((await runtime.execute({...command, sources: [importWorkbookRangeDocument(altered)]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute(command)).status).toBe("unchanged");
});

it("rejects oversized width work without modifying the target", async () => {
  const sourceRuntime = new WorkbookRuntime({rows: 10, cols: 1000}, () => {});
  const source = sourceRuntime.snapshot().captureRange(id, range(0, 0, 0, 999));
  const runtime = new WorkbookRuntime({rows: 10, cols: 10, calculationLimits: {maxMaterializedCells: 50}}, () => {});
  const before = runtime.snapshot(); let published = 0; runtime.subscribe(() => published++);
  expect(await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(0, 0), options})).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(runtime.snapshot()).toBe(before); expect(published).toBe(0);
});
