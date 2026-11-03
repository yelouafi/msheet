import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import {WorkbookRuntime} from "../WorkbookRuntime";
import type {SingleWorkbookCommand} from "../commands";
import {readStoredCell} from "../internal/cell-store";
const id = "sheet-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const options = {mode: "values" as const, operation: "none" as const, skipBlanks: false, transpose: false};
const write = (row: number, col: number, input: string): SingleWorkbookCommand => ({kind: "cells.write", sheetId: id, writes: [{row, col, input}]});
const cell = (runtime: WorkbookRuntime, row: number, col = 0) => readStoredCell(runtime.read().state.document.sheets[id].cells, row, col);

it("pastes formatted formula results as numbers even when display is empty or padded", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  expect((await runtime.execute({kind: 'workbook.batch', commands: [
    write(0, 0, '=0'), write(1, 0, '=0'), write(2, 0, '=-1.5'),
    {kind: 'cells.format', sheetId: id, writes: [
      {row: 0, col: 0, format: {displayFormat: '#'}},
      {row: 1, col: 0, format: {displayFormat: '0;-0;"-"??'}},
      {row: 2, col: 0, format: {displayFormat: '??.?'}},
    ]},
  ]})).status).toBe('committed');
  const source = runtime.snapshot().captureRange(id, range(0, 0, 2, 0));
  expect((await runtime.execute({kind: 'range.pasteSpecial', sources: [source], targetSheetId: id,
    targetRange: range(5, 0, 7, 0), options})).status).toBe('committed');
  expect(runtime.snapshot().cells(id, range(5, 0, 7, 0)).map(entry => entry.cell.value)).toEqual([
    {kind: 'number', value: 0}, {kind: 'number', value: 0}, {kind: 'number', value: -1.5},
  ]);
  expect([cell(runtime, 5), cell(runtime, 6), cell(runtime, 7)]).toMatchObject([
    {present: true, value: {content: {kind: 'literal', input: '0', value: {kind: 'number', value: 0}}}},
    {present: true, value: {content: {kind: 'literal', input: '0', value: {kind: 'number', value: 0}}}},
    {present: true, value: {content: {kind: 'literal', input: '-1.5', value: {kind: 'number', value: -1.5}}}},
  ]);
});

it("publishes values from captured formulas once and restores exact state through undo/redo", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "workbook.batch", commands: [write(0, 0, "3"), write(0, 1, "=A1*2"), write(3, 2, "old"),
    {kind: "cells.annotate", sheetId: id, writes: [{row: 3, col: 2, note: {author: "Ada", text: "keep"}}]}]});
  const source = runtime.snapshot().captureRange(id, range(0, 0, 0, 1));
  await runtime.execute(write(0, 0, "100"));
  const before = runtime.read().state; let published = 0; runtime.subscribe(() => published++);
  const result = await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(3, 2, 4, 2), options: {...options, transpose: true}});
  expect(result.status).toBe("committed"); expect(published).toBe(1);
  expect(cell(runtime, 3, 2)).toMatchObject({value: {note: {text: "keep"}, content: {kind: "literal", value: {value: 3}}}});
  expect(cell(runtime, 4, 2)).toMatchObject({value: {content: {kind: "literal", value: {value: 6}}}});
  const after = runtime.read().state;
  if (result.status !== "committed") throw new Error("Expected paste");
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});

it("keeps disjoint gaps outside protected write coverage and rolls back later failures", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "workbook.batch", commands: [write(0, 0, "1"), write(2, 0, "2"),
    {kind: "cells.format", sheetId: id, writes: [{row: 5, col: 0, format: {locked: false}}, {row: 7, col: 0, format: {locked: false}}]}]});
  const sources = [0, 2].map(row => runtime.snapshot().captureRange(id, range(row, 0)));
  await runtime.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: {...defaults}}});
  const command = {kind: "range.pasteSpecial" as const, sources, targetSheetId: id, targetRange: range(5, 0, 7, 0), options};
  expect((await runtime.execute(command)).status).toBe("committed");
  expect(cell(runtime, 6).present).toBe(false);
  const before = runtime.snapshot();
  expect(await runtime.execute({kind: "workbook.batch", commands: [command, {...command, targetRange: range(7, 0, 9, 0)}]})).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(runtime.snapshot()).toBe(before);
});

it("validates only selected, non-skipped cells against the final batch rules", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute(write(0, 0, "TRUE"));
  const source = runtime.snapshot().captureRange(id, range(0, 0, 1, 0));
  await runtime.execute(write(6, 0, "Existing invalid value"));
  const paste = {kind: "range.pasteSpecial" as const, sources: [source], targetSheetId: id, targetRange: range(5, 0, 6, 0), options: {...options, skipBlanks: true}};
  const validation = {kind: "dataValidation.create" as const, sheetId: id, definition: {ranges: [range(5, 0, 6, 0)], allowBlank: false,
    invalidBehavior: "reject" as const, condition: {kind: "boolean" as const}}};
  expect((await runtime.execute({kind: "workbook.batch", commands: [paste, validation]})).status).toBe("committed");
  const before = runtime.snapshot();
  expect(await runtime.execute({...paste, options})).toMatchObject({status: "rejected", code: "dataValidation"});
  expect(runtime.snapshot()).toBe(before);
});

it("requires every destination spill cell, even if its anchor is selected", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "workbook.batch", commands: [write(0, 0, "9"), write(5, 0, "={1;2}")]});
  const snapshot = runtime.snapshot(), single = snapshot.captureRange(id, range(0, 0));
  expect((await runtime.execute({kind: "range.pasteSpecial", sources: [single], targetSheetId: id, targetRange: range(5, 0), options})).status).toBe("rejected");
  const withBlank = snapshot.captureRange(id, range(0, 0, 1, 0));
  expect((await runtime.execute({kind: "range.pasteSpecial", sources: [withBlank], targetSheetId: id, targetRange: range(5, 0, 6, 0), options: {...options, skipBlanks: true}})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(snapshot);
  expect((await runtime.execute({kind: "range.pasteSpecial", sources: [withBlank], targetSheetId: id, targetRange: range(5, 0, 6, 0), options})).status).toBe("committed");
  expect(cell(runtime, 5)).toMatchObject({value: {content: {value: {value: 9}}}});
  expect(runtime.snapshot().cell(id, {row: 6, col: 0})?.value ?? null).toBe(null);
});

it("uses original destination values for overlapping arithmetic and recalculates translated formulas", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "workbook.batch", commands: [write(0, 0, "2"), write(1, 0, "3"), write(2, 0, "5")]});
  const source = runtime.snapshot().captureRange(id, range(0, 0, 1, 0));
  expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(1, 0, 2, 0), options: {...options, operation: "multiply"}})).status).toBe("committed");
  expect(cell(runtime, 1)).toMatchObject({value: {content: {value: {value: 6}}}});
  expect(cell(runtime, 2)).toMatchObject({value: {content: {value: {value: 15}}}});
  await runtime.execute(write(0, 1, "=A1*2"));
  const formula = runtime.snapshot().captureRange(id, range(0, 1));
  expect((await runtime.execute({kind: "range.pasteSpecial", sources: [formula], targetSheetId: id, targetRange: range(1, 1), options: {...options, mode: "formula"}})).status).toBe("committed");
  expect(cell(runtime, 1, 1)).toMatchObject({value: {content: {formula: "=A2*2"}}});
  expect(runtime.snapshot().cell(id, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 12});
});

it("rejects merged destinations without publishing", async () => {
  const runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute(write(0, 0, "1"));
  const source = runtime.snapshot().captureRange(id, range(0, 0));
  await runtime.execute({kind: "cells.merge", sheetId: id, range: range(3, 0, 3, 1), mode: "all", coveredContent: "discard"});
  const before = runtime.snapshot();
  expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(3, 0), options})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
});

it("rejects writes into generated Pivot results and preserves both source and report", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "workbook.batch", commands: [write(0, 0, "Amount"), write(1, 0, "3"), write(2, 0, "7")]});
  expect((await runtime.execute({kind: "pivot.create", name: "Report", sheetId: id, anchor: {row: 5, col: 2},
    source: {kind: "range", sheetId: id, range: range(0, 0, 2, 0), fieldIds: ["amount"], refreshPolicy: "manual"},
    definition: {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum"}]}})).status).toBe("committed");
  const before = runtime.snapshot(), source = before.captureRange(id, range(1, 0));
  expect(await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(5, 2), options})).toMatchObject({status: "rejected", code: "invalidPasteSpecial"});
  expect(runtime.snapshot()).toBe(before);
});

it("bounds total tiled work without publishing partial cells or growing the grid", async () => {
  const sourceRuntime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await sourceRuntime.execute(write(0, 0, "1"));
  const source = sourceRuntime.snapshot().captureRange(id, range(0, 0));
  const runtime = new WorkbookRuntime({rows: 10, cols: 10, calculationLimits: {maxMaterializedCells: 100}}, () => {});
  const before = runtime.snapshot(); let published = 0; runtime.subscribe(() => published++);
  expect(await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(0, 0, 999999, 0), options})).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(runtime.snapshot()).toBe(before); expect(published).toBe(0);
});
