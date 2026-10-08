import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use historical wire fixtures");});
vi.mock("@msheet/session", () => {throw Error("Use current session entry");});
import {createWorkbookSession} from "@msheet/session/runtime";
import richPayload from "./fixtures/legacy-clipboard-rich.json";
import disjointPayload from "./fixtures/legacy-clipboard-disjoint.json";
import cutPayload from "./fixtures/legacy-clipboard-cut.json";
import {decodeLegacyWorkbookClipboard} from "@msheet/msheet-format/clipboard";
it("imports a legacy-produced clipboard with formulas, styles, borders and rules", async () => {
  const documents = decodeLegacyWorkbookClipboard(JSON.stringify(richPayload));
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
  const source = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await source.pasteText("1\n100\n9");
  const sourceBefore = source.snapshot().workbook.document();
  const documents = decodeLegacyWorkbookClipboard(JSON.stringify(disjointPayload));
  expect(documents).toHaveLength(2);
  const target = createWorkbookSession({rows: 20, cols: 10}, () => {});
  expect((await target.pasteClipboardDocuments(documents)).status).toBe("committed");
  expect(target.snapshot().workbook.document().sheets["sheet-1"].conditionalFormats).toHaveLength(1);
  expect(target.snapshot().workbook.format("sheet-1", {row: 2, col: 0}).format?.bold).toBe(true);
  expect(target.snapshot().workbook.cell("sheet-1", {row: 1, col: 0})).toBeUndefined();
  expect((await target.pasteClipboardDocuments(decodeLegacyWorkbookClipboard(JSON.stringify(cutPayload)))).status).toBe("committed");
  expect(source.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("1");
  expect(source.snapshot().workbook.document()).toEqual(sourceBefore); source.dispose(); target.dispose();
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
