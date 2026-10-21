import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookFormatPainterReadModel} from "../workbook-format-painter";
const sheetId = "sheet-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});

it("captures independently of clipboard data and tiles retained formatting without changing values", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("Source\t=1+2");
  session.selectCell(sheetId, {row: 0, col: 0}); await session.formatSelection({bold: true, displayFormat: "0.00"});
  session.selectCell(sheetId, {row: 0, col: 1}); await session.formatSelection({italic: true});
  await session.applyBorderPreset("top");
  await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
    ranges: [range(0, 1)], condition: {type: "formula", formula: "=A1>0"}, format: {textColor: "#aa0000"}}});
  session.copySelection(); const clipboard = session.snapshot().clipboard, clipboardDocument = session.exportClipboardDocuments();
  session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 0, 1)]});
  const history = session.snapshot().history;
  expect(session.captureFormatPainter().status).toBe("captured");
  const captured = session.snapshot();
  expect(captured.clipboard).toBe(clipboard); expect(session.exportClipboardDocuments()).toEqual(clipboardDocument);
  expect(captured.clipboardOverlayVisible).toBe(false); expect(captured.history).toEqual(history);
  expect(getWorkbookFormatPainterReadModel(captured)).toMatchObject({active: true, sourceRangeLabel: "A1:B1"});
  await session.formatSelection({bold: false, italic: false});
  session.selectCell(sheetId, {row: 3, col: 3}); await session.pasteText("11\t12\t13\t14\n21\t22\t23\t24");
  const before = session.snapshot().workbook.document();
  expect((await session.paintFormats()).status).toBe("committed");
  const after = session.snapshot();
  expect(after.formatPainter).toBeNull(); expect(after.clipboard).toBe(clipboard); expect(after.clipboardOverlayVisible).toBe(false);
  expect(after.workbook.cell(sheetId, {row: 3, col: 3})).toMatchObject({input: "11", format: {bold: true, displayFormat: "0.00"}});
  expect(after.workbook.cell(sheetId, {row: 4, col: 6})).toMatchObject({input: "24", format: {italic: true}});
  expect(Object.keys(after.workbook.sheet(sheetId).borderEdges).length).toBeGreaterThan(Object.keys(before.sheets[sheetId].borderEdges).length);
  expect(after.workbook.sheet(sheetId).conditionalFormats?.some(rule => rule.condition.type === "formula" && rule.condition.formula === "=D4>0")).toBe(true);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  expect(getWorkbookFormatPainterReadModel(captured).active).toBe(true); session.dispose();
});

it("keeps a rejected paint armed, clears successful unchanged paints, and cancels on editing", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.formatSelection({bold: true}); session.captureFormatPainter();
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}}});
  const source = session.snapshot().formatPainter;
  session.selectCell(sheetId, {row: 3, col: 3});
  expect((await session.paintFormats()).status).toBe("rejected"); expect(session.snapshot().formatPainter).toBe(source);
  expect(session.cancelFormatPainter()).toBe(true); expect(session.cancelFormatPainter()).toBe(false);
  session.dispose();
  const empty = createWorkbookSession({}, () => {});
  empty.captureFormatPainter(); const depth = empty.snapshot().history.undoDepth;
  expect((await empty.paintFormats()).status).toBe("unchanged"); expect(empty.snapshot().formatPainter).toBeNull();
  expect(empty.snapshot().history.undoDepth).toBe(depth);
  empty.captureFormatPainter(); empty.beginEdit("draft"); expect(empty.snapshot().formatPainter).toBeNull();
  expect(empty.captureFormatPainter().status).toBe("rejected"); empty.dispose();
});

it("preserves a newer capture and navigation when an earlier submitted paint finishes", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.formatSelection({bold: true}); session.captureFormatPainter();
  session.selectCell(sheetId, {row: 3, col: 3}); const pending = session.paintFormats();
  session.selectCell(sheetId, {row: 7, col: 7}); session.captureFormatPainter();
  const newer = session.snapshot().formatPainter;
  expect((await pending).status).toBe("committed");
  expect(session.snapshot().formatPainter).toBe(newer); expect(session.snapshot().selection.activeCell).toEqual({row: 7, col: 7});
  expect(session.snapshot().workbook.cell(sheetId, {row: 3, col: 3})?.format?.bold).toBe(true); session.dispose();
});

it("paints blank source formatting over a merged destination without changing its merge or content", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  session.captureFormatPainter();
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 3, input: "Keep"}]});
  await session.execute({kind: "cells.merge", sheetId, range: range(3, 3, 3, 4), mode: "all", coveredContent: "reject"});
  session.selectCell(sheetId, {row: 3, col: 3}); await session.formatSelection({bold: true});
  const before = session.snapshot().workbook.document();
  expect((await session.paintFormats()).status).toBe("committed");
  expect(session.snapshot().workbook.cell(sheetId, {row: 3, col: 3})?.input).toBe("Keep");
  expect(session.snapshot().workbook.cell(sheetId, {row: 3, col: 3})?.format?.bold).toBeUndefined();
  expect(session.snapshot().workbook.document().sheets[sheetId].merges).toEqual(before.sheets[sheetId].merges);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before); session.dispose();
});
it("Format Painter retains raw theme font fill and border specs without materializing the shared default", async () => {
  const session = createWorkbookSession({rows: 8, cols: 8}, () => {});
  const format = {textColor: {kind: "theme", slot: "accent1", tint: 0.5}, bgColor: {kind: "theme", slot: "lt2", tint: -0.5}} as const;
  expect((await session.formatSelection(format)).status).toBe("committed");
  session.setBorderStyle({color: {kind: "theme", slot: "accent2", tint: -0.25}, width: 3, lineStyle: "double"});
  expect((await session.applyBorderPreset("right")).status).toBe("committed");
  expect(session.captureFormatPainter().status).toBe("captured");
  session.selectCell(sheetId, {row: 3, col: 2});
  const before = session.snapshot().workbook.document();
  expect((await session.paintFormats()).status).toBe("committed");
  const after = session.snapshot().workbook.document();
  expect(after.sheets[sheetId].cells).toHaveLength(2);
  expect(session.snapshot().workbook.cell(sheetId, {row: 3, col: 2})?.format).toEqual(format);
  expect(Object.keys(after.sheets[sheetId].borderEdges)).toHaveLength(2);
  expect(after.sheets[sheetId].borderEdges["v:3:3"]?.start?.style).toEqual({color: {kind: "theme", slot: "accent2", tint: -0.25}, width: 3, lineStyle: "double"});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  session.dispose();
});
