import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("@msheet/session", () => {throw Error("Use current session entry");});
import {createWorkbookSession} from "@msheet/session/runtime";
import {WorkbookInteractionController} from "@msheet/interaction";
import {decodeLegacyWorkbookClipboard, LEGACY_WORKBOOK_CLIPBOARD_MIME, WORKBOOK_DOCUMENT_CLIPBOARD_MIME} from "@msheet/msheet-format/clipboard";
import {handleWorkbookTextCopyEvent, handleWorkbookTextCutEvent} from "../workbook-text-copy-event";
import {ErrorType} from "@msheet/core/errors";

const id = "sheet-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});

it("pastes replacement-produced formulas and rich metadata through the legacy MIME decoder into the current consumer", async () => {
  const source = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const controller = new WorkbookInteractionController(source, () => {});
  const target = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  const targetId = target.snapshot().activeSheetId;
  const setup = await source.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: id, writes: [{row: 2, col: 1, input: "3"}, {row: 2, col: 2, input: "=B3*2"}]},
    {kind: "cells.format", sheetId: id, writes: [{row: 2, col: 1, format: {bold: true}}]},
    {kind: "cells.annotate", sheetId: id, writes: [{row: 2, col: 1, note: {author: "Author", text: "copied note"}, hyperlink: {kind: "external", target: "https://example.com/"}}]},
    {kind: "cells.borders", sheetId: id, writes: [{row: 2, col: 1, side: "right", style: {color: "#ff0000", width: 2, lineStyle: "dashed"}}]},
    {kind: "sheet.setDimensions", sheetId: id, axis: "column", writes: [{index: 1, size: 144}]},
    {kind: "conditionalFormat.create", sheetId: id, definition: {ranges: [range(1, 1, 3, 2)],
      condition: {type: "formula", formula: "=B2>0"}, format: {italic: true}}},
    {kind: "dataValidation.create", sheetId: id, definition: {ranges: [range(1, 1, 3, 1)],
      condition: {kind: "customFormula", formula: "=B2>0", formulaAnchor: {row: 1, col: 1}}, invalidBehavior: "reject", allowBlank: true}},
  ]});
  expect(setup, JSON.stringify(setup)).toMatchObject({status: "committed"});
  source.select(id, {activeCell: {row: 2, col: 1}, ranges: [range(2, 1, 2, 3)]});
  const values = new Map<string, string>();
  const copied = handleWorkbookTextCopyEvent({defaultPrevented: false, preventDefault() {},
    clipboardData: {setData: (type, text) => values.set(type, text)}}, controller, "grid");
  expect(copied?.status).toBe("copied");
  expect(values.has(WORKBOOK_DOCUMENT_CLIPBOARD_MIME)).toBe(true);
  expect(values.has(LEGACY_WORKBOOK_CLIPBOARD_MIME)).toBe(true);
  const payload = JSON.parse(values.get(LEGACY_WORKBOOK_CLIPBOARD_MIME)!);
  expect(decodeLegacyWorkbookClipboard(JSON.stringify(payload), values.get("text/plain"))).not.toBeNull();
  expect(decodeLegacyWorkbookClipboard(JSON.stringify(payload), "mismatched text")).toBeNull();
  await target.execute({kind: "cells.write", sheetId: targetId, writes: [{row: 5, col: 5, input: "clear me"}]});
  target.selectCell(targetId, {row: 5, col: 3});
  expect(await target.pasteClipboardDocuments(decodeLegacyWorkbookClipboard(JSON.stringify(payload), values.get("text/plain")))).toMatchObject({status: "committed"});
  expect(target.snapshot().workbook.cell(targetId, {row: 5, col: 3})).toMatchObject({input: "3", value: {kind: "number", value: 3},
    format: {bold: true}, note: {author: "Author", text: "copied note"}, hyperlink: {kind: "external", target: "https://example.com/"}});
  expect(target.snapshot().workbook.cell(targetId, {row: 5, col: 4})).toMatchObject({input: "=D6*2", value: {kind: "number", value: 6}});
  expect(target.snapshot().workbook.cell(targetId, {row: 5, col: 5})?.input ?? "").toBe("");
  expect(target.snapshot().workbook.sheet(targetId).borderEdges["v:4:5"].start?.style.color).toBe("#ff0000");
  expect(target.snapshot().workbook.sheet(targetId).conditionalFormats).toMatchObject([{ranges: [range(5, 3, 5, 4)],
    condition: {type: "formula", formula: "=D6>0"}}]);
  expect(target.snapshot().workbook.sheet(targetId).dataValidationRules).toMatchObject([{ranges: [range(5, 3)],
    condition: {kind: "customFormula", formula: "=D6>0", formulaAnchor: {row: 5, col: 3}}}]);
  expect(await target.execute({kind: "cells.write", sheetId: targetId, writes: [{row: 5, col: 3, input: "-1"}]})).toMatchObject({status: "rejected"});
  expect(await target.pasteSpecial({mode: "column-width", operation: "none", transpose: false, skipBlanks: false})).toMatchObject({status: "committed"});
  expect(target.snapshot().workbook.sheet(targetId).columnWidths[3]).toBe(144);
  controller.dispose(); source.dispose(); target.dispose();
});

it("exports cuts as detached copies and retains gaps between selected areas", async () => {
  const source = createWorkbookSession({rows: 20, cols: 10}, () => {}), controller = new WorkbookInteractionController(source, () => {});
  await source.pasteText("3\t=A1*2\nprivate gap\tprivate gap\n7\t=A3*2");
  const target = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  const targetId = target.snapshot().activeSheetId;
  const values = new Map<string, string>(), event = {defaultPrevented: false, preventDefault() {},
    clipboardData: {setData: (type: string, text: string) => values.set(type, text)}};
  source.select(id, {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 0, 1), range(2, 0, 2, 1)]});
  handleWorkbookTextCopyEvent(event, controller, "grid");
  const payload = JSON.parse(values.get(LEGACY_WORKBOOK_CLIPBOARD_MIME)!);
  expect(decodeLegacyWorkbookClipboard(JSON.stringify(payload), values.get("text/plain"))).not.toBeNull();
  expect(decodeLegacyWorkbookClipboard(JSON.stringify(payload), "mismatched text")).toBeNull();
  expect(payload.clipboard.cells["1,0"]).toBeUndefined();
  await target.execute({kind: "cells.write", sheetId: targetId, writes: [{row: 6, col: 2, input: "keep gap"}]});
  target.selectCell(targetId, {row: 5, col: 2});
  expect(await target.pasteClipboardDocuments(decodeLegacyWorkbookClipboard(JSON.stringify(payload), values.get("text/plain")))).toMatchObject({status: "committed"});
  expect(target.snapshot().workbook.cell(targetId, {row: 5, col: 3})).toMatchObject({input: "=C6*2", value: {kind: "number", value: 6}});
  expect(target.snapshot().workbook.cell(targetId, {row: 7, col: 3})).toMatchObject({input: "=C8*2", value: {kind: "number", value: 14}});
  expect(target.snapshot().workbook.cell(targetId, {row: 6, col: 2})?.value).toBe("keep gap");
  source.selectCell(id, {row: 0, col: 0});
  expect(handleWorkbookTextCutEvent(event, controller, "grid")?.status).toBe("cut");
  const cut = JSON.parse(values.get(LEGACY_WORKBOOK_CLIPBOARD_MIME)!);
  expect(cut.clipboardMode).toBe("copy");
  expect(cut.clipboard.cutSource).toBeUndefined();
  target.selectCell(targetId, {row: 9, col: 2});
  expect(await target.pasteClipboardDocuments(decodeLegacyWorkbookClipboard(JSON.stringify(cut), values.get("text/plain")))).toMatchObject({status: "committed"});
  expect(source.snapshot().workbook.cell(id, {row: 0, col: 0})?.input).toBe("3");
  controller.dispose(); source.dispose(); target.dispose();
});

it("preserves literal formula-looking text, errors and captured values through legacy MIME and current Paste Special", async () => {
  const source = createWorkbookSession({rows: 20, cols: 10}, () => {}), controller = new WorkbookInteractionController(source, () => {});
  const literal = (input: string, value: unknown) => ({content: {kind: "literal", input, value}});
  expect((await source.pasteClipboardDocuments([{range: range(0, 0, 0, 5), sheet: {id, name: "Sheet1", gridRows: 20, gridCols: 10,
    cells: [
      {row: 0, col: 0, data: {...literal("=text", "=text"), note: {author: "A", text: "literal"}}},
      {row: 0, col: 1, data: literal("#DIV/0!", {kind: "error", type: ErrorType.DIV0})},
      {row: 0, col: 2, data: {content: {kind: "formula", formula: "=2*3"}}},
      {row: 0, col: 3, data: literal("=1+2", {kind: "number", value: 7.5})},
      {row: 0, col: 4, data: literal("=ERROR", {kind: "error", type: ErrorType.DIV0})},
      {row: 0, col: 5, data: literal("=TRUE+FALSE", true)},
    ], borderEdges: {}}}])).status).toBe("committed");
  const values = new Map<string, string>();
  handleWorkbookTextCopyEvent({defaultPrevented: false, preventDefault() {}, clipboardData: {setData: (type, text) => values.set(type, text)}}, controller, "grid");
  const payload = JSON.parse(values.get(LEGACY_WORKBOOK_CLIPBOARD_MIME)!);
  const target = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;});
  const targetId = target.snapshot().activeSheetId;
  target.selectCell(targetId, {row: 3, col: 1});
  expect(await target.pasteClipboardDocuments(decodeLegacyWorkbookClipboard(JSON.stringify(payload), values.get("text/plain")))).toMatchObject({status: "committed"});
  expect(target.snapshot().workbook.cell(targetId, {row: 3, col: 1})).toMatchObject({input: "=text", value: "=text", note: {text: "literal"}});
  expect(target.snapshot().workbook.cell(targetId, {row: 3, col: 2})?.value).toMatchObject({kind: "error", type: ErrorType.DIV0});
  expect(target.snapshot().workbook.cell(targetId, {row: 3, col: 2})?.value).toMatchObject({type: ErrorType.DIV0});
  expect(target.snapshot().workbook.cell(targetId, {row: 3, col: 3})).toMatchObject({input: "=2*3", value: {kind: "number", value: 6}});
  expect(target.snapshot().workbook.cell(targetId, {row: 3, col: 4})).toMatchObject({input: "7.5", value: {kind: "number", value: 7.5}});
  expect(target.snapshot().workbook.cell(targetId, {row: 3, col: 5})?.value).toMatchObject({type: ErrorType.DIV0});
  expect(target.snapshot().workbook.cell(targetId, {row: 3, col: 6})?.value).toBe(true);
  expect(target.snapshot().workbook.document().sheets[targetId].cells.find(cell => cell.row === 3 && cell.col === 1)?.data.content).toEqual({kind: "literal", input: "=text", value: "=text", source: {kind: "text"}});
  target.selectCell(targetId, {row: 5, col: 1});
  expect(await target.pasteSpecial({mode: "values", operation: "none", transpose: false, skipBlanks: false})).toMatchObject({status: "committed"});
  expect(target.snapshot().workbook.cell(targetId, {row: 5, col: 1})?.value).toBe("=text");
  expect(target.snapshot().workbook.cell(targetId, {row: 5, col: 2})?.value).toMatchObject({kind: "error", type: ErrorType.DIV0});
  expect(target.snapshot().workbook.cell(targetId, {row: 5, col: 3})).toMatchObject({input: "6", value: {kind: "number", value: 6}});
  controller.dispose(); source.dispose(); target.dispose();
});
