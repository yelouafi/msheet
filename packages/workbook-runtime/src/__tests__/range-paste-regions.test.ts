import {expect, it} from "vitest";
import {createWorkbookRuntime, exportWorkbookRangeDocument, importWorkbookRangeDocument} from "../index";
const sheetId = "sheet-1";
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "1"}, {row: 2, col: 0, input: "9"}]},
    {kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}],
      condition: {kind: "number", mode: "decimal", operator: "greaterThan", operand: {kind: "formula", formula: "=B1"}}, allowBlank: true, invalidBehavior: "warn"}},
    {kind: "conditionalFormat.create", sheetId, definition: {ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}],
      condition: {type: "formula", formula: "=A1>0"}, format: {bold: true}}},
  ]});
  const sources = [0, 2].map(row => runtime.snapshot().captureRange(sheetId, {start: {row, col: 0}, end: {row, col: 0}}));
  return {runtime, sources};
}
it("combines rule bindings and validation owners over disjoint destinations", async () => {
  const {runtime, sources} = await fixture(), before = runtime.snapshot();
  const result = await runtime.execute({kind: "range.pasteRegions", sources, targetSheetId: sheetId, targetStart: {row: 4, col: 2}});
  expect(result.status).toBe("committed");
  const sheet = runtime.snapshot().document().sheets[sheetId];
  expect(sheet.dataValidationRules).toHaveLength(2); expect(sheet.conditionalFormats).toHaveLength(2);
  for (const rule of [sheet.dataValidationRules![1], sheet.conditionalFormats![1]]) {
    expect(rule.ranges).toHaveLength(2); expect(rule.formulaBindings?.[0].bindings).toHaveLength(2);
  }
  expect(runtime.snapshot().format(sheetId, {row: 4, col: 2}).format?.bold).toBe(true);
  expect(runtime.snapshot().format(sheetId, {row: 6, col: 2}).format?.bold).toBe(true);
  const copied = runtime.snapshot().captureRange(sheetId, {start: {row: 4, col: 2}, end: {row: 6, col: 2}});
  expect(() => importWorkbookRangeDocument(JSON.parse(JSON.stringify(exportWorkbookRangeDocument(copied))))).not.toThrow();
  if (result.status !== "committed") throw new Error("Expected paste");
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
});
it("rejects overlapping sources and inconsistent shared definitions without partial publication", async () => {
  const {runtime, sources} = await fixture(), before = runtime.snapshot();
  expect((await runtime.execute({kind: "range.pasteRegions", sources: [sources[0], sources[0]], targetSheetId: sheetId, targetStart: {row: 4, col: 2}})).status).toBe("rejected");
  const changed = JSON.parse(JSON.stringify(exportWorkbookRangeDocument(sources[1])));
  changed.sheet.conditionalFormats[0].format = {italic: true};
  expect((await runtime.execute({kind: "range.pasteRegions", sources: [sources[0], importWorkbookRangeDocument(changed)], targetSheetId: sheetId, targetStart: {row: 4, col: 2}})).status).toBe("rejected");
  expect(runtime.snapshot()).toBe(before);
});
