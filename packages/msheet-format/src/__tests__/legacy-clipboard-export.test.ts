import {expect, it} from "vitest";
import {createWorkbookRuntime, exportWorkbookRangeDocument} from "@msheet/workbook-runtime";
import {decodeLegacyWorkbookClipboard, encodeLegacyWorkbookClipboard} from "../clipboard";

const id = "sheet-1", at = {row: 0, col: 0};
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const empty = () => ({range: range(0, 0), sheet: {id, name: "Sheet1", gridRows: 10, gridCols: 10, cells: [], borderEdges: {}}});

it("validates before exporting and rejects conflicting, oversized and accessor-backed captures", () => {
  const document = empty();
  expect(encodeLegacyWorkbookClipboard([document])).not.toBeNull();
  expect(encodeLegacyWorkbookClipboard(null)).toBeNull();
  expect(encodeLegacyWorkbookClipboard(Array.from({length: 1025}, () => document))).toBeNull();
  expect(encodeLegacyWorkbookClipboard([{...document, range: range(0, 0, 250_000, 0), sheet: {...document.sheet, gridRows: 250_001}}])).toBeNull();
  const filled = {...document, sheet: {...document.sheet, cells: [{...at, data: {content: {kind: "literal", input: "1", value: {kind: "number", value: 1}}}}]}};
  expect(encodeLegacyWorkbookClipboard([filled, document])).toBeNull();
  expect(encodeLegacyWorkbookClipboard([document, filled])).toBeNull();
  let invoked = false;
  const accessor = {...document}; Object.defineProperty(accessor, "sheet", {get() {invoked = true; return document.sheet;}});
  expect(encodeLegacyWorkbookClipboard([accessor])).toBeNull(); expect(invoked).toBe(false);
  expect(JSON.parse(encodeLegacyWorkbookClipboard([document])!).clipboard.columnWidths).toBeUndefined();
  const encoded = encodeLegacyWorkbookClipboard([document], "copied")!;
  expect(decodeLegacyWorkbookClipboard(encoded, "copied")).not.toBeNull();
  expect(decodeLegacyWorkbookClipboard(encoded, "changed")).toBeNull();
  expect(decodeLegacyWorkbookClipboard(encoded)).toBeNull();
});

it("keeps rule priorities and a shared statistical population across disjoint captures", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  for (const definition of [
    {ranges: [range(2, 0)], condition: {type: "formula" as const, formula: "=TRUE"}, format: {bold: true}, stopIfTrue: true},
    {ranges: [range(0, 0, 2, 0)], condition: {type: "averageValues" as const, operator: "aboveAverage" as const}, format: {italic: true}},
  ]) expect((await runtime.execute({kind: "conditionalFormat.create", sheetId: id, definition})).status).toBe("committed");
  const captures = [0, 2].map(row => exportWorkbookRangeDocument(runtime.snapshot().captureRange(id, range(row, 0))));
  const encoded = encodeLegacyWorkbookClipboard(captures);
  expect(encoded).not.toBeNull();
  const {conditionalFormats} = JSON.parse(encoded!).clipboard;
  expect(conditionalFormats).toMatchObject([
    {priority: 0, ranges: [range(2, 0)], stopIfTrue: true, condition: {type: "formula"}},
    {priority: 1, ranges: [range(0, 0), range(2, 0)], condition: {type: "averageValues"}},
  ]);
});

it("does not serialize an incorrect legacy rule after structural formula history", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "conditionalFormat.create", sheetId: id, definition: {ranges: [range(0, 0, 2, 0)],
    condition: {type: "formula", formula: "=B1>0"}, format: {bold: true}}});
  await runtime.execute({kind: "sheet.spliceAxis", sheetId: id, axis: "row", operation: "insert", index: 1, count: 1});
  const captured = exportWorkbookRangeDocument(runtime.snapshot().captureRange(id, range(0, 0, 3, 0)));
  expect(captured.sheet.conditionalFormats![0].formulaBindings?.length).toBeGreaterThan(0);
  expect(encodeLegacyWorkbookClipboard([captured])).toBeNull();
});
