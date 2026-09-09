import {exportWorkbookRangeDocument, importWorkbookRangeDocument} from "../workbook-range-document";
import {expect, it} from "vitest";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {readRangeCopySource, type WorkbookRangeCopySource} from "../range-copy-source";
import {readStoredCell, storedCells} from "../internal/cell-store";
import {ownData} from "../internal/owned-data";
import type {AuthoredCell} from "../model/workbook";
const id = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 0, col: 0}};
it("captures copy-time content from a retained snapshot without retaining unrelated cell records", async () => {
  const runtime = new WorkbookRuntime({rows: 1000000, cols: 20}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "Before"}, {row: 999999, col: 0, input: "Outside"}]});
  const snapshot = runtime.snapshot();
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "After"}]});
  const token = snapshot.captureRange(id, range), captured = readRangeCopySource(token);
  expect(token).toMatchObject({sheetId: id, rows: 1, cols: 1, range});
  expect(readStoredCell<AuthoredCell>(captured.sheet.cells, 0, 0)).toMatchObject({value: {content: {value: "Before"}}});
  expect([...storedCells(captured.sheet.cells)]).toHaveLength(1);
  expect(readStoredCell(captured.sheet.cells, 999999, 0).present).toBe(false);
  expect(ownData({source: token}).source).toBe(token);
  expect(Object.isFrozen(token)).toBe(true); expect(Object.isFrozen(captured)).toBe(true);
  expect(() => readRangeCopySource(JSON.parse(JSON.stringify(token)) as WorkbookRangeCopySource)).toThrow(/Unknown/);
});
it("rejects merged or invalid capture ranges without affecting the source snapshot", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  expect((await runtime.execute({kind: "cells.merge", sheetId: id, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, mode: "all", coveredContent: "discard"})).status).toBe("committed");
  const snapshot = runtime.snapshot();
  expect(() => snapshot.captureRange(id, range)).toThrow(/merged/);
  expect(() => snapshot.captureRange(id, {...range, sheet: "Other"})).toThrow(/Invalid/);
  expect(() => snapshot.captureRange("missing", range)).toThrow(/Missing/);
  expect(runtime.snapshot()).toBe(snapshot);
});
it("retains only selected border owners and rule coverage while preserving formula bases", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 20}, () => {});
  const sourceRange = {start: {row: 0, col: 0}, end: {row: 5, col: 0}};
  const outside = {start: {row: 10, col: 0}, end: {row: 10, col: 0}};
  const result = await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "dataValidation.create", sheetId: id, definition: {ranges: [sourceRange], allowBlank: true, invalidBehavior: "warn",
      condition: {kind: "number", mode: "decimal", operator: "greaterThan", operand: {kind: "formula", formula: "=B1"}}}},
    {kind: "dataValidation.create", sheetId: id, definition: {ranges: [outside], allowBlank: true, invalidBehavior: "warn", condition: {kind: "boolean"}, inputMessage: {message: "Unrelated message"}}},
    {kind: "conditionalFormat.create", sheetId: id, definition: {ranges: [sourceRange], stopIfTrue: false,
      condition: {type: "formula", formula: "=A1>0"}, format: {bold: true}}},
    {kind: "cells.borders", sheetId: id, writes: [
      {row: 2, col: 0, side: "right", style: {color: "#ff0000"}},
      {row: 2, col: 1, side: "left", style: {color: "#00ff00"}},
      {row: 10, col: 0, side: "right", style: {color: "#0000ff"}},
    ]},
  ]});
  expect(result, JSON.stringify(result)).toMatchObject({status: "committed"});
  const selected = {start: {row: 2, col: 0}, end: {row: 3, col: 0}};
  const before = runtime.snapshot(), token = before.captureRange(id, selected), captured = readRangeCopySource(token).sheet;
  expect(Object.keys(captured).sort()).toEqual(["borderEdges", "cells", "columnWidths", "conditionalFormats", "dataValidationRules", "gridCols", "gridRows", "id", "merges", "name"]);
  expect(captured.dataValidationRules).toHaveLength(1);
  expect(captured.dataValidationRules?.[0].ranges).toEqual([selected]);
  expect(captured.conditionalFormats?.[0].ranges).toEqual([selected]);
  expect(captured.conditionalFormats?.[0].formulaAnchor).toEqual({row: 0, col: 0});
  expect(Object.keys(captured.borderEdges)).toEqual(["v:1:2"]);
  expect(captured.borderEdges["v:1:2"].start?.style.color).toBe("#ff0000");
  expect(captured.borderEdges["v:1:2"].end).toBeUndefined();
  expect(JSON.stringify(captured)).not.toContain("Unrelated message");
  const direct = await runtime.execute({kind: "range.copy", sourceSheetId: id, sourceRange: selected, targetSheetId: id, targetStart: {row: 7, col: 2}});
  expect(direct.status).toBe("committed");
  const expected = runtime.snapshot().document();
  if (direct.status !== "committed") throw new Error("Expected direct copy");
  await runtime.restore(direct.commit.history, "undo");
  expect((await runtime.execute({kind: "range.paste", source: importWorkbookRangeDocument(JSON.parse(JSON.stringify(exportWorkbookRangeDocument(token)))), targetSheetId: id, targetStart: {row: 7, col: 2}})).status).toBe("committed");
  expect(runtime.snapshot().document().sheets).toEqual(expected.sheets);
  expect(before.document().sheets[id].dataValidationRules).toHaveLength(2);
});
it("retains copy-time formula and spill results separately from authored paste content", async () => {
  const {FORMULA_FUNCTION_PACKS} = await import("@msheet/formula-packs-full-preset");
  const runtime = new WorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "=SEQUENCE(2)"}, {row: 0, col: 1, input: "=C1*2"}, {row: 0, col: 2, input: "3"}]},
    {kind: "sheet.setDimensions", sheetId: id, axis: "column", writes: [{index: 0, size: 123}, {index: 2, size: 234}]},
  ]});
  const token = runtime.snapshot().captureRange(id, {start: {row: 0, col: 0}, end: {row: 1, col: 1}});
  const captured = readRangeCopySource(token);
  expect(readStoredCell(captured.sheet.cells, 1, 0)).toMatchObject({value: {content: {kind: "literal", value: null}}});
  expect(readStoredCell(captured.values!, 1, 0)).toMatchObject({value: {kind: "number", value: 2}});
  expect(readStoredCell(captured.values!, 0, 1)).toMatchObject({value: {kind: "number", value: 6}});
  expect(captured.sheet.columnWidths).toEqual({0: 123});
  await runtime.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 2, input: "9"}]});
  const imported = readRangeCopySource(importWorkbookRangeDocument(JSON.parse(JSON.stringify(exportWorkbookRangeDocument(token)))));
  expect(readStoredCell(imported.values!, 0, 1)).toMatchObject({value: {kind: "number", value: 6}});
  expect(imported.sheet.columnWidths).toEqual({0: 123});
});
