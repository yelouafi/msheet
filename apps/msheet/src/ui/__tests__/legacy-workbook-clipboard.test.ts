import {expect, it} from "vitest";
import {SpreadsheetEngine} from "@msheet/workbook";
import {SpreadsheetSession, createWorkbookSession} from "@msheet/session";
import {decodeLegacyWorkbookClipboard} from "@msheet/msheet-format/clipboard";
it("imports a legacy-produced clipboard with formulas, styles, borders and rules", async () => {
  const engine = new SpreadsheetEngine({persistence: null, rows: 20, cols: 10}), legacy = new SpreadsheetSession(engine);
  const id = legacy.getState().activeSheetId;
  engine.setCellInput(id, 2, 1, "3"); engine.setCellInput(id, 2, 2, "+B3*2");
  engine.formatCells(id, [{row: 2, col: 1}], {bold: true});
  engine.patchBorderEdges(id, [{key: "v:2:2", owner: "start", style: {color: "#ff0000", width: 2, lineStyle: "dashed"}}]);
  engine.addConditionalFormatRule(id, {ranges: [{start: {row: 2, col: 1}, end: {row: 2, col: 2}}],
    condition: {type: "formula", formula: "=B3>0"}, format: {italic: true}});
  engine.addListDataValidationRule(id, {ranges: [{start: {row: 2, col: 1}, end: {row: 2, col: 1}}], values: ["3", "4"], invalidBehavior: "warn"});
  engine.setColumnWidth(id, 1, 144);
  legacy.selection.setRange({row: 2, col: 1}, {row: 2, col: 2}); legacy.clipboard.copy();
  const documents = decodeLegacyWorkbookClipboard(JSON.stringify(legacy.clipboard.getPayload()));
  expect(documents).toMatchObject([{values: [
    {row: 2, col: 1, data: {kind: "number", value: 3}}, {row: 2, col: 2, data: {kind: "number", value: 6}},
  ], sheet: {columnWidths: {1: 144}}}]);
  const target = createWorkbookSession({rows: 20, cols: 10}, () => {});
  target.selectCell("sheet-1", {row: 5, col: 3});
  const outcome = await target.pasteClipboardDocuments(documents);
  expect(outcome, JSON.stringify(outcome)).toMatchObject({status: "committed"});
  expect(target.snapshot().workbook.cell("sheet-1", {row: 5, col: 4})?.input).toBe("=D6*2");
  expect(target.snapshot().workbook.cell("sheet-1", {row: 5, col: 4})?.value).toEqual({kind: "number", value: 6});
  expect(target.snapshot().workbook.format("sheet-1", {row: 5, col: 3}).format).toMatchObject({bold: true, italic: true});
  expect(target.snapshot().workbook.document().sheets["sheet-1"].borderEdges["v:4:5"].start?.style.color).toBe("#ff0000");
  expect(target.snapshot().workbook.document().sheets["sheet-1"].dataValidationRules).toHaveLength(1);
  target.dispose();
});
it("rejects oversized, malformed and unselected legacy data", () => {
  expect(decodeLegacyWorkbookClipboard("x".repeat(8_000_001))).toBeNull();
  expect(decodeLegacyWorkbookClipboard("{" )).toBeNull();
  expect(decodeLegacyWorkbookClipboard(JSON.stringify({clipboardMode: "cut", clipboard: {bounds: {topLeft: {row: 0, col: 0}, bottomRight: {row: 2, col: 0}},
    ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}], cells: {"2,0": {input: "outside", calculatedValue: "outside"}}}}))).toBeNull();
});
it("preserves disjoint legacy rule populations and copies cut payloads without deleting sources", async () => {
  const engine = new SpreadsheetEngine({persistence: null, rows: 20, cols: 10}), legacy = new SpreadsheetSession(engine);
  const id = legacy.getState().activeSheetId;
  engine.setCellInput(id, 0, 0, "1"); engine.setCellInput(id, 1, 0, "100"); engine.setCellInput(id, 2, 0, "9");
  engine.addConditionalFormatRule(id, {ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}],
    condition: {type: "averageValues", operator: "aboveAverage"}, format: {bold: true}});
  legacy.selection.setActiveCell({row: 0, col: 0});
  legacy.selection.selectTableRange({topLeft: {row: 2, col: 0}, bottomRight: {row: 2, col: 0}}, true);
  legacy.clipboard.copy();
  const documents = decodeLegacyWorkbookClipboard(JSON.stringify(legacy.clipboard.getPayload()));
  expect(documents).toHaveLength(2);
  const target = createWorkbookSession({rows: 20, cols: 10}, () => {});
  expect((await target.pasteClipboardDocuments(documents)).status).toBe("committed");
  expect(target.snapshot().workbook.document().sheets["sheet-1"].conditionalFormats).toHaveLength(1);
  expect(target.snapshot().workbook.format("sheet-1", {row: 2, col: 0}).format?.bold).toBe(true);
  expect(target.snapshot().workbook.cell("sheet-1", {row: 1, col: 0})).toBeUndefined();
  legacy.selection.setActiveCell({row: 0, col: 0}); legacy.clipboard.cut();
  expect((await target.pasteClipboardDocuments(decodeLegacyWorkbookClipboard(JSON.stringify(legacy.clipboard.getPayload())))).status).toBe("committed");
  expect(engine.getCellData(id, 0, 0)?.input).toBe("1"); target.dispose();
});
it("keeps explicitly materialized formula-looking text literal", async () => {
  const documents = decodeLegacyWorkbookClipboard(JSON.stringify({clipboardMode: "copy", clipboard: {
    sourceSheetId: "s", sourceSheetName: "Source", bounds: {topLeft: {row: 0, col: 0}, bottomRight: {row: 0, col: 0}},
    cells: {"0,0": {input: "=text", materializedValue: {value: "=text", source: {kind: "text"}}, calculatedValue: "=text", valueText: "=text"}},
  }}));
  const target = createWorkbookSession({}, () => {});
  expect((await target.pasteClipboardDocuments(documents)).status).toBe("committed");
  expect(target.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.value).toBe("=text"); target.dispose();
});
