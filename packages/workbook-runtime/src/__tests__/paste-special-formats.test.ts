import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {exportWorkbookRangeDocument, importWorkbookRangeDocument} from "../workbook-range-document";
const id = "sheet-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const options = {mode: "formats" as const, operation: "divide" as const, transpose: false, skipBlanks: false};

it("transposes borders with source precedence, retains adjacent owners, and restores exact history", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "cells.borders", sheetId: id, writes: [
    {row: 0, col: 1, side: "left", style: {color: "#0000ff"}},
    {row: 0, col: 0, side: "right", style: {color: "#ff0000"}},
    {row: 0, col: 0, side: "top", style: {color: "#00ff00"}},
    {row: 3, col: 2, side: "right", style: {color: "#aaaaaa"}},
    {row: 3, col: 3, side: "right", style: {color: "#bbbbbb"}},
  ]});
  await runtime.execute({kind: "cells.format", sheetId: id, writes: [{row: 0, col: 0, format: {bold: true}}]});
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 3, col: 3, input: "Keep"}]});
  await runtime.execute({kind: "cells.annotate", sheetId: id, writes: [{row: 3, col: 3, note: {author: "Ada", text: "keep"}}]});
  const source = runtime.snapshot().captureRange(id, range(0, 0, 0, 1)), before = runtime.read().state;
  let published = 0; runtime.subscribe(() => published++);
  const result = await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(3, 3, 4, 3), options: {...options, transpose: true}});
  expect(result.status).toBe("committed"); expect(published).toBe(1);
  const after = runtime.read().state, edges = after.document.sheets[id].borderEdges;
  expect(edges["h:4:3"].start?.style.color).toBe("#ff0000");
  expect(edges["h:4:3"].end?.style.color).toBe("#0000ff");
  expect(edges["h:4:3"].start!.order).toBeGreaterThan(edges["h:4:3"].end!.order);
  expect(edges["v:3:3"].start).toBe(before.document.sheets[id].borderEdges["v:3:3"].start);
  expect(edges["v:3:3"].end?.style.color).toBe("#00ff00");
  expect(edges["v:3:3"].end!.order).toBeGreaterThan(edges["v:3:3"].start!.order);
  expect(edges["v:4:3"]).toBeUndefined();
  expect(runtime.snapshot().cell(id, {row: 3, col: 3})).toMatchObject({value: "Keep", note: {text: "keep"}, format: {bold: true}});
  if (result.status !== "committed") throw new Error("Expected paste");
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});

it("keeps one statistical conditional-format population across disjoint tiles", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 5, col: 2, input: "1"}, {row: 6, col: 2, input: "100"},
    {row: 7, col: 2, input: "9"}, {row: 8, col: 2, input: "3"}, {row: 10, col: 2, input: "7"}]});
  await runtime.execute({kind: "conditionalFormat.create", sheetId: id, definition: {ranges: [range(0, 0, 2, 0)],
    condition: {type: "averageValues", operator: "aboveAverage"}, format: {bold: true}}});
  await runtime.execute({kind: "dataValidation.create", sheetId: id, definition: {ranges: [range(5, 2, 10, 2)], condition: {kind: "boolean"}, allowBlank: false, invalidBehavior: "reject"}});
  const sources = [0, 2].map(row => runtime.snapshot().captureRange(id, range(row, 0))), before = runtime.read().state;
  expect((await runtime.execute({kind: "range.pasteSpecial", sources, targetSheetId: id, targetRange: range(5, 2, 10, 2), options})).status).toBe("committed");
  const rules = runtime.snapshot().document().sheets[id].conditionalFormats!;
  expect(rules).toHaveLength(2); expect(rules[1].ranges).toHaveLength(3);
  expect(runtime.snapshot().format(id, {row: 5, col: 2}).format?.bold).not.toBe(true);
  expect(runtime.snapshot().format(id, {row: 7, col: 2}).format?.bold).toBe(true);
  expect(runtime.snapshot().format(id, {row: 8, col: 2}).format?.bold).not.toBe(true);
  expect(runtime.snapshot().format(id, {row: 10, col: 2}).format?.bold).toBe(true);
  expect(runtime.read().state.document.sheets[id].dataValidationRules).toBe(before.document.sheets[id].dataValidationRules);
});

it("preserves skipped blank formatting, conditional rules and borders", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "1"}]});
  await runtime.execute({kind: "cells.format", sheetId: id, writes: [{row: 5, col: 2, format: {italic: true}}, {row: 6, col: 2, format: {italic: true}}]});
  await runtime.execute({kind: "cells.borders", sheetId: id, writes: [{row: 5, col: 2, side: "right", style: {color: "#ff0000"}}, {row: 6, col: 2, side: "right", style: {color: "#ff0000"}}]});
  await runtime.execute({kind: "conditionalFormat.create", sheetId: id, definition: {ranges: [range(5, 2, 6, 2)], condition: {type: "formula", formula: "=TRUE"}, format: {bold: true}}});
  const source = runtime.snapshot().captureRange(id, range(0, 0, 1, 0));
  expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(5, 2, 6, 2), options: {...options, skipBlanks: true}})).status).toBe("committed");
  const sheet = runtime.snapshot().document().sheets[id];
  expect(sheet.borderEdges["v:3:5"]).toBeUndefined(); expect(sheet.borderEdges["v:3:6"].start?.style.color).toBe("#ff0000");
  expect(runtime.snapshot().format(id, {row: 5, col: 2}).format?.italic).not.toBe(true);
  expect(runtime.snapshot().format(id, {row: 6, col: 2}).format).toMatchObject({italic: true, bold: true});
  expect(sheet.conditionalFormats![0].ranges).toEqual([range(6, 2)]);
});

it("transposes conditional formula bindings and survives range document round trips", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "conditionalFormat.create", sheetId: id, definition: {ranges: [range(0, 0, 0, 1)], condition: {type: "formula", formula: "=A2>0"}, format: {bold: true}}});
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 4, col: 3, input: "0"}, {row: 5, col: 3, input: "1"}]});
  const source = importWorkbookRangeDocument(JSON.parse(JSON.stringify(exportWorkbookRangeDocument(runtime.snapshot().captureRange(id, range(0, 0, 0, 1))))));
  expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(3, 3, 4, 3), options: {...options, transpose: true}})).status).toBe("committed");
  expect(runtime.snapshot().format(id, {row: 3, col: 3}).format?.bold).not.toBe(true);
  expect(runtime.snapshot().format(id, {row: 4, col: 3}).format?.bold).toBe(true);
  expect(() => importWorkbookRangeDocument(JSON.parse(JSON.stringify(exportWorkbookRangeDocument(runtime.snapshot().captureRange(id, range(3, 3, 4, 3))))))).not.toThrow();
});

it("permits formatting locked cells with permission", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.format", sheetId: id, writes: [{row: 0, col: 0, format: {bold: true}}]})).status).toBe("committed");
    const source = runtime.snapshot().captureRange(id, range(0, 0));
    expect((await runtime.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: {...defaults, formatCells: true}}})).status).toBe("committed");
    expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(5, 2), options})).status).toBe("committed");
    expect(runtime.snapshot().authoredFormat(id, {row: 5, col: 2})).toEqual({bold: true});
    const before = runtime.snapshot();
    expect(await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 5, col: 2, input: "7"}]})).toMatchObject({status: "rejected", code: "worksheetProtected"});
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(2);
  } finally {runtime.dispose();}
});

it("protection-only format differences remain unchanged with formatCells permission", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.format", sheetId: id, writes: [{row: 0, col: 0, format: {locked: false, hiddenFormula: true}}]})).status).toBe("committed");
    const source = runtime.snapshot().captureRange(id, range(0, 0));
    expect((await runtime.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: {...defaults, formatCells: true}}})).status).toBe("committed");
    const before = runtime.snapshot();
    expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(5, 2), options})).status).toBe("unchanged");
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().authoredFormat(id, {row: 5, col: 2})).toBeUndefined();
    expect(runtime.snapshot().document().sheets[id].cells).toHaveLength(1);
  } finally {runtime.dispose();}
});

it("formats table totals without introducing content overrides", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "table.create", name: "Sales", sheetId: id, start: {row: 0, col: 0}, end: {row: 3, col: 1}});
  await runtime.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true});
  await runtime.execute({kind: "cells.format", sheetId: id, writes: [{row: 10, col: 0, format: {bold: true}}]});
  const source = runtime.snapshot().captureRange(id, range(10, 0)), before = runtime.snapshot().tables;
  expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(4, 0), options})).status).toBe("committed");
  expect(runtime.snapshot().tables).toEqual(before);
  expect(runtime.snapshot().tables["table-1"].columns[0].totalOverride).toBeUndefined();
});

it("formats merged cells and individual spill children without changing content owners", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "cells.format", sheetId: id, writes: [{row: 0, col: 0, format: {bold: true}}]});
  const source = runtime.snapshot().captureRange(id, range(0, 0));
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 5, col: 2, input: "={1;2}"}]});
  await runtime.execute({kind: "cells.merge", sheetId: id, range: range(8, 2, 8, 3), mode: "all", coveredContent: "discard"});
  const command = {kind: "range.pasteSpecial" as const, sources: [source], targetSheetId: id, targetRange: range(6, 2), options};
  expect((await runtime.execute(command)).status).toBe("committed");
  expect(runtime.snapshot().cell(id, {row: 6, col: 2})).toMatchObject({value: {kind: "number", value: 2}, spill: {kind: "child"}, format: {bold: true}});
  const merges = runtime.snapshot().document().sheets[id].merges;
  expect((await runtime.execute({...command, targetRange: range(8, 3)})).status).toBe("committed");
  expect(runtime.snapshot().document().sheets[id].merges).toEqual(merges);
});

it("rejects protected rule changes and rolls back a later batch failure", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "conditionalFormat.create", sheetId: id, definition: {ranges: [range(0, 0)], condition: {type: "formula", formula: "=TRUE"}, format: {bold: true}}});
  const source = runtime.snapshot().captureRange(id, range(0, 0));
  await runtime.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: {...defaults, formatCells: true}}});
  const command = {kind: "range.pasteSpecial" as const, sources: [source], targetSheetId: id, targetRange: range(5, 2), options}, before = runtime.snapshot();
  expect(await runtime.execute(command)).toMatchObject({status: "rejected", code: "worksheetProtected"}); expect(runtime.snapshot()).toBe(before);
  await runtime.execute({kind: "sheet.unprotect", sheetId: id});
  const unprotected = runtime.snapshot();
  expect((await runtime.execute({kind: "workbook.batch", commands: [command, {kind: "cells.write", sheetId: "missing", writes: [{row: 0, col: 0, input: "Fail"}]}]})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(unprotected);
});
