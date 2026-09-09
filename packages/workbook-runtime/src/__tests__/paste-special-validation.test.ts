import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults} from "@msheet/core/protection";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {exportWorkbookRangeDocument, importWorkbookRangeDocument} from "../workbook-range-document";
const id = "sheet-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const options = {mode: "validation" as const, operation: "multiply" as const, transpose: false, skipBlanks: false};
const bool = (ranges: ReturnType<typeof range>[]) => ({ranges, condition: {kind: "boolean" as const}, allowBlank: false, invalidBehavior: "reject" as const});

it("preserves one validation owner across disjoint tiles, gaps, other metadata and exact history", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "dataValidation.create", sheetId: id, definition: bool([range(0, 0, 2, 0)])});
  await runtime.execute({kind: "dataValidation.create", sheetId: id, definition: {ranges: [range(5, 2, 10, 2)], condition: {kind: "list", source: {kind: "literal", values: ["Old"]}}, allowBlank: true, invalidBehavior: "warn"}});
  await runtime.execute({kind: "conditionalFormat.create", sheetId: id, definition: {ranges: [range(5, 2, 10, 2)], condition: {type: "formula", formula: "=TRUE"}, format: {bold: true}}});
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 5, col: 2, input: "Existing invalid value"}]});
  const sources = [0, 2].map(row => runtime.snapshot().captureRange(id, range(row, 0)));
  const before = runtime.read().state; let publications = 0; runtime.subscribe(() => publications++);
  const result = await runtime.execute({kind: "range.pasteSpecial", sources, targetSheetId: id, targetRange: range(5, 2, 10, 2), options});
  expect(result.status).toBe("committed"); expect(publications).toBe(1);
  const after = runtime.read().state, sheet = runtime.snapshot().document().sheets[id];
  const copied = sheet.dataValidationRules!.filter(rule => !before.document.sheets[id].dataValidationRules!.some(old => old.id === rule.id));
  expect(copied).toHaveLength(1); expect(copied[0].ranges).toHaveLength(3);
  expect(runtime.snapshot().dataValidation(id, {row: 6, col: 2})?.rule.condition.kind).toBe("list");
  expect(runtime.snapshot().dataValidation(id, {row: 7, col: 2})?.rule.condition.kind).toBe("boolean");
  expect(after.document.sheets[id].cells).toBe(before.document.sheets[id].cells);
  expect(after.document.sheets[id].conditionalFormats).toBe(before.document.sheets[id].conditionalFormats);
  if (result.status !== "committed") throw new Error("Expected paste");
  await runtime.restore(result.commit.history, "undo"); expect(runtime.read().state).toBe(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.read().state).toBe(after);
});

it("transposes relative validation formulas across runtimes with colliding sheet IDs", async () => {
  const sourceRuntime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await sourceRuntime.execute({kind: "sheet.rename", sheetId: id, name: "Origin"});
  await sourceRuntime.execute({kind: "dataValidation.create", sheetId: id, definition: {ranges: [range(0, 0, 0, 1)],
    condition: {kind: "customFormula", formula: "=A2>0", formulaAnchor: {row: 0, col: 0}}, allowBlank: false, invalidBehavior: "reject"}});
  const source = importWorkbookRangeDocument(JSON.parse(JSON.stringify(exportWorkbookRangeDocument(sourceRuntime.snapshot().captureRange(id, range(0, 0, 0, 1))))));
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "sheet.rename", sheetId: id, name: "Destination"});
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 4, col: 3, input: "0"}, {row: 5, col: 3, input: "1"}]});
  expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(3, 3, 4, 3), options: {...options, transpose: true}})).status).toBe("committed");
  const write = (row: number, input: string) => ({kind: "cells.write" as const, sheetId: id, writes: [{row, col: 3, input}]});
  expect(await runtime.execute(write(3, "10"))).toMatchObject({status: "rejected", code: "dataValidation"});
  expect((await runtime.execute(write(4, "1"))).status).toBe("committed");
  expect((await runtime.execute(write(3, "10"))).status).toBe("committed");
  const document = exportWorkbookRangeDocument(runtime.snapshot().captureRange(id, range(3, 3, 4, 3)));
  expect(() => importWorkbookRangeDocument(JSON.parse(JSON.stringify(document)))).not.toThrow();
  expect(runtime.snapshot().document().sheets[id].dataValidationRules).toHaveLength(1);
});

it("skip blanks preserves old rules and blank source coverage clears rules without changing cells", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "TRUE"}]});
  await runtime.execute({kind: "dataValidation.create", sheetId: id, definition: bool([range(5, 2, 6, 2)])});
  const source = runtime.snapshot().captureRange(id, range(0, 0, 1, 0));
  const command = {kind: "range.pasteSpecial" as const, sources: [source], targetSheetId: id, targetRange: range(5, 2, 6, 2), options: {...options, skipBlanks: true}};
  expect((await runtime.execute(command)).status).toBe("committed");
  expect(runtime.snapshot().dataValidation(id, {row: 5, col: 2})).toBeNull();
  expect(runtime.snapshot().dataValidation(id, {row: 6, col: 2})?.rule.condition.kind).toBe("boolean");
  expect((await runtime.execute({...command, options})).status).toBe("committed");
  expect(runtime.snapshot().dataValidation(id, {row: 6, col: 2})).toBeNull();
});

it("validation paste permits merged destinations but not protected ones", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "dataValidation.create", sheetId: id, definition: bool([range(0, 0)])});
  const source = runtime.snapshot().captureRange(id, range(0, 0));
  await runtime.execute({kind: "cells.merge", sheetId: id, range: range(5, 2, 5, 3), mode: "all", coveredContent: "discard"});
  const command = {kind: "range.pasteSpecial" as const, sources: [source], targetSheetId: id, targetRange: range(5, 2), options};
  expect((await runtime.execute(command)).status).toBe("committed");
  await runtime.execute({kind: "sheet.protect", sheetId: id, definition: {permissions: {...defaults, formatCells: true}}});
  const before = runtime.snapshot();
  expect(await runtime.execute(command)).toMatchObject({status: "rejected", code: "worksheetProtected"}); expect(runtime.snapshot()).toBe(before);
});

it("final batch validation sees pasted rules and rejects the entire candidate", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "dataValidation.create", sheetId: id, definition: bool([range(0, 0)])});
  const source = runtime.snapshot().captureRange(id, range(0, 0)), before = runtime.snapshot();
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: id, writes: [{row: 5, col: 2, input: "Invalid"}]},
    {kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(5, 2), options},
  ]})).toMatchObject({status: "rejected", code: "dataValidation"});
  expect(runtime.snapshot()).toBe(before);
});

it("rejects conflicting shared rule definitions without retaining partial metadata", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "dataValidation.create", sheetId: id, definition: bool([range(0, 0, 2, 0)])});
  const sources = [0, 2].map(row => runtime.snapshot().captureRange(id, range(row, 0)));
  const changed = JSON.parse(JSON.stringify(exportWorkbookRangeDocument(sources[1])));
  changed.sheet.dataValidationRules[0].allowBlank = true;
  const before = runtime.snapshot();
  expect((await runtime.execute({kind: "range.pasteSpecial", sources: [sources[0], importWorkbookRangeDocument(changed)], targetSheetId: id,
    targetRange: range(5, 2, 7, 2), options})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
});

it("grows the target for imported rules without requiring captured cell values", async () => {
  const sourceRuntime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  await sourceRuntime.execute({kind: "dataValidation.create", sheetId: id, definition: bool([range(0, 0, 1, 0)])});
  const document = JSON.parse(JSON.stringify(exportWorkbookRangeDocument(sourceRuntime.snapshot().captureRange(id, range(0, 0, 1, 0)))));
  delete document.values;
  const source = importWorkbookRangeDocument(document), runtime = new WorkbookRuntime({rows: 10, cols: 10}, () => {});
  expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(9, 9, 10, 9), options})).status).toBe("committed");
  expect(runtime.snapshot().document().sheets[id].gridRows).toBe(11);
  expect(runtime.snapshot().dataValidation(id, {row: 10, col: 9})?.rule.condition.kind).toBe("boolean");
  const before = runtime.snapshot();
  expect((await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(9, 9, 10, 9), options: {...options, skipBlanks: true}})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
});

it("bounds transpose metadata preparation before any rule or dimension publication", async () => {
  const sourceRuntime = new WorkbookRuntime({rows: 100, cols: 100}, () => {});
  await sourceRuntime.execute({kind: "dataValidation.create", sheetId: id, definition: bool([range(0, 0, 99, 99)])});
  const source = sourceRuntime.snapshot().captureRange(id, range(0, 0, 99, 99));
  const runtime = new WorkbookRuntime({rows: 10, cols: 10, calculationLimits: {maxMaterializedCells: 100}}, () => {}), before = runtime.snapshot();
  expect(await runtime.execute({kind: "range.pasteSpecial", sources: [source], targetSheetId: id, targetRange: range(0, 0, 99, 99), options: {...options, transpose: true}})).toMatchObject({status: "rejected", code: "calculationLimit"});
  expect(runtime.snapshot()).toBe(before);
});
