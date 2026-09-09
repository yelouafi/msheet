import {expect, it} from "vitest";
import {SpreadsheetEngine} from "@msheet/workbook";
import {SpreadsheetSession, createWorkbookSession, isSpreadsheetClipboardPayload} from "@msheet/session";
import {WorkbookInteractionController} from "@msheet/interaction";
import {LEGACY_WORKBOOK_CLIPBOARD_MIME, WORKBOOK_DOCUMENT_CLIPBOARD_MIME} from "@msheet/msheet-format/clipboard";
import {handleWorkbookTextCopyEvent, handleWorkbookTextCutEvent} from "../workbook-text-copy-event";
import {ErrorType, SpreadsheetError} from "@msheet/core/errors";

const id = "sheet-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});

it("pastes replacement-produced formulas and rich metadata into the legacy consumer", async () => {
  const source = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const controller = new WorkbookInteractionController(source, () => {});
  const engine = new SpreadsheetEngine({persistence: null, rows: 20, cols: 10}), target = new SpreadsheetSession(engine);
  const targetId = target.getState().activeSheetId;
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
  expect(isSpreadsheetClipboardPayload(payload), JSON.stringify(payload)).toBe(true);
  engine.setCellInput(targetId, 5, 5, "clear me");
  target.selection.setActiveCell({row: 5, col: 3});
  expect(target.clipboard.pastePayload(payload)).toMatchObject({ok: true});
  expect(engine.getCellData(targetId, 5, 3)).toMatchObject({input: "3", value: {kind: "number", value: 3},
    format: {bold: true}, note: {author: "Author", text: "copied note"}, hyperlink: {kind: "external", target: "https://example.com/"}});
  expect(engine.getCellData(targetId, 5, 4)).toMatchObject({input: "=D6*2", value: {kind: "number", value: 6}});
  expect(engine.getCellData(targetId, 5, 5)?.input ?? "").toBe("");
  expect(engine.getSheet(targetId)!.borderEdges["v:4:5"].start?.style.color).toBe("#ff0000");
  expect(engine.getSheet(targetId)!.conditionalFormats).toMatchObject([{ranges: [range(5, 3, 5, 4)],
    condition: {type: "formula", formula: "=D6>0"}}]);
  expect(engine.getSheet(targetId)!.dataValidationRules).toMatchObject([{ranges: [range(5, 3)],
    condition: {kind: "customFormula", formula: "=D6>0", formulaAnchor: {row: 5, col: 3}}}]);
  expect(engine.setCellInput(targetId, 5, 3, "-1")).toMatchObject({ok: false});
  target.clipboard.pasteSpecial("column-width");
  expect(engine.getSheet(targetId)!.columnWidths[3]).toBe(144);
  controller.dispose(); source.dispose();
});

it("exports cuts as detached copies and retains gaps between selected areas", async () => {
  const source = createWorkbookSession({rows: 20, cols: 10}, () => {}), controller = new WorkbookInteractionController(source, () => {});
  await source.pasteText("3\t=A1*2\nprivate gap\tprivate gap\n7\t=A3*2");
  const engine = new SpreadsheetEngine({persistence: null, rows: 20, cols: 10}), target = new SpreadsheetSession(engine);
  const targetId = target.getState().activeSheetId;
  const values = new Map<string, string>(), event = {defaultPrevented: false, preventDefault() {},
    clipboardData: {setData: (type: string, text: string) => values.set(type, text)}};
  source.select(id, {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 0, 1), range(2, 0, 2, 1)]});
  handleWorkbookTextCopyEvent(event, controller, "grid");
  const payload = JSON.parse(values.get(LEGACY_WORKBOOK_CLIPBOARD_MIME)!);
  expect(isSpreadsheetClipboardPayload(payload)).toBe(true);
  expect(payload.clipboard.cells["1,0"]).toBeUndefined();
  engine.setCellInput(targetId, 6, 2, "keep gap");
  target.selection.setActiveCell({row: 5, col: 2});
  expect(target.clipboard.pastePayload(payload)).toMatchObject({ok: true});
  expect(engine.getCellData(targetId, 5, 3)).toMatchObject({input: "=C6*2", value: {kind: "number", value: 6}});
  expect(engine.getCellData(targetId, 7, 3)).toMatchObject({input: "=C8*2", value: {kind: "number", value: 14}});
  expect(engine.getCellData(targetId, 6, 2)?.value).toBe("keep gap");
  source.selectCell(id, {row: 0, col: 0});
  expect(handleWorkbookTextCutEvent(event, controller, "grid")?.status).toBe("cut");
  const cut = JSON.parse(values.get(LEGACY_WORKBOOK_CLIPBOARD_MIME)!);
  expect(cut.clipboardMode).toBe("copy");
  expect(cut.clipboard.cutSource).toBeUndefined();
  target.selection.setActiveCell({row: 9, col: 2});
  expect(target.clipboard.pastePayload(cut)).toMatchObject({ok: true});
  expect(source.snapshot().workbook.cell(id, {row: 0, col: 0})?.input).toBe("3");
  controller.dispose(); source.dispose();
});

it("preserves literal formula-looking text, errors and captured values for legacy Paste Special", async () => {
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
  const engine = new SpreadsheetEngine({persistence: null, rows: 20, cols: 10}), target = new SpreadsheetSession(engine);
  const targetId = target.getState().activeSheetId;
  target.selection.setActiveCell({row: 3, col: 1});
  expect(target.clipboard.pastePayload(payload)).toMatchObject({ok: true});
  expect(engine.getCellData(targetId, 3, 1)).toMatchObject({input: "'=text", value: "=text", note: {text: "literal"}});
  expect(engine.getCellData(targetId, 3, 2)?.value).toBeInstanceOf(SpreadsheetError);
  expect(engine.getCellData(targetId, 3, 2)?.value).toMatchObject({type: ErrorType.DIV0});
  expect(engine.getCellData(targetId, 3, 3)).toMatchObject({input: "=2*3", value: {kind: "number", value: 6}});
  expect(engine.getCellData(targetId, 3, 4)).toMatchObject({input: "7.5", value: {kind: "number", value: 7.5}});
  expect(engine.getCellData(targetId, 3, 5)?.value).toMatchObject({type: ErrorType.DIV0});
  expect(engine.getCellData(targetId, 3, 6)?.value).toBe(true);
  target.selection.setActiveCell({row: 5, col: 1});
  target.clipboard.pasteSpecial("values");
  expect(engine.getCellData(targetId, 5, 1)?.value).toBe("=text");
  expect(engine.getCellData(targetId, 5, 2)?.value).toBeInstanceOf(SpreadsheetError);
  expect(engine.getCellData(targetId, 5, 3)).toMatchObject({input: "6", value: {kind: "number", value: 6}});
  controller.dispose(); source.dispose();
});
