import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
const id = "sheet-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const options = {mode: "values" as const, operation: "none" as const, transpose: false, skipBlanks: false};

it.each(["values", "formula", "formats", "validation", "column-width"] as const)("dispatches %s through the session with exact undo/redo selection", async mode => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "workbook.batch", commands: [
    {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "=1+2"}, {row: 3, col: 2, input: "7"}]},
    {kind: "cells.format", sheetId: id, writes: [{row: 0, col: 0, format: {bold: true}}]},
    {kind: "sheet.setDimensions", sheetId: id, axis: "column", writes: [{index: 0, size: 144}]},
    {kind: "dataValidation.create", sheetId: id, definition: {ranges: [range(0, 0)], condition: {kind: "boolean"}, allowBlank: false, invalidBehavior: "warn"}},
  ]});
  session.selectCell(id, {row: 0, col: 0}); session.copySelection();
  session.selectCell(id, {row: 3, col: 2}); const before = session.snapshot();
  expect((await session.execute({kind: "session.pasteSpecial", options: {...options, mode}})).status).toBe("committed");
  const after = session.snapshot(), target = after.workbook.cell(id, {row: 3, col: 2});
  if (mode === "values" || mode === "formula") expect(target?.value).toEqual({kind: "number", value: 3});
  else expect(target?.value).toEqual({kind: "number", value: 7});
  if (mode === "formula") expect(target?.input).toBe("=1+2");
  if (mode === "formats") expect(target?.format?.bold).toBe(true);
  if (mode === "validation") expect(after.workbook.dataValidation(id, {row: 3, col: 2})?.rule.condition.kind).toBe("boolean");
  if (mode === "column-width") expect(after.workbook.document().sheets[id].columnWidths[2]).toBe(144);
  expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(session.snapshot().selection).toEqual(before.selection);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(session.snapshot().selection).toEqual(after.selection);
  session.dispose();
});

it("tiles a selected rectangle with transposed disjoint areas while preserving gaps", async () => {
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {});
  await session.pasteText("1\t=1+1\nsecret\tsecret\n3\t=2+2");
  session.select(id, {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 0, 1), range(2, 0, 2, 1)]}); session.copySelection();
  session.select(id, {activeCell: {row: 5, col: 4}, ranges: [range(5, 4, 8, 9)]});
  expect((await session.pasteSpecial({...options, transpose: true})).status).toBe("committed");
  expect(session.snapshot().workbook.cell(id, {row: 8, col: 9})?.value).toEqual({kind: "number", value: 4});
  expect(session.snapshot().workbook.cell(id, {row: 5, col: 5})?.value ?? null).toBeNull();
  expect(session.snapshot().selection.ranges).toEqual([range(5, 4, 8, 9)]);
  session.dispose();
});

it("uses one source tile for incompatible selections and whole-row selections", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("1\t2"); session.copySelection();
  for (const selected of [range(3, 2, 3, 4), range(3, 0, 3, 9)]) {
    if (selected.end.col === 9) {
      session.goTo("4:4");
      session.select(id, {...session.snapshot().selection, activeCell: {row: 3, col: 2}});
    } else session.select(id, {activeCell: {row: 3, col: 2}, ranges: [selected]});
    expect((await session.pasteSpecial(options)).status).not.toBe("rejected");
    expect(session.snapshot().selection.ranges).toEqual([range(3, 2, 3, 3)]);
  }
  session.dispose();
});

it("keeps queued source/options/target while respecting newer navigation and clipboard", async () => {
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {});
  await session.pasteText("3\t=A1*2"); session.copySelection(); session.selectCell(id, {row: 3, col: 2});
  const input = {...options};
  const pending = session.pasteSpecial(input); input.transpose = true;
  session.clearClipboard(); session.selectCell(id, {row: 10, col: 10});
  expect((await pending).status).toBe("committed");
  expect(session.snapshot().workbook.cell(id, {row: 3, col: 3})?.value).toEqual({kind: "number", value: 6});
  expect(session.snapshot().selection.activeCell).toEqual({row: 10, col: 10}); expect(session.snapshot().clipboard).toBeNull();
  session.dispose();
});

it("uses a stale cut capture as a copy and converts only that retained clipboard to copy", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("1"); session.cutSelection();
  await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "99"}]});
  session.selectCell(id, {row: 3, col: 2});
  expect((await session.pasteSpecial(options)).status).toBe("committed");
  expect(session.snapshot().clipboard?.mode).toBe("copy");
  session.selectCell(id, {row: 4, col: 2}); expect((await session.pasteClipboard()).status).toBe("committed");
  expect(session.snapshot().workbook.cell(id, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 99});
  expect(session.snapshot().workbook.cell(id, {row: 4, col: 2})?.value).toEqual({kind: "number", value: 1});
  session.dispose();
});

it("pastes imported documents without replacing the local clipboard and rejects malformed data atomically", async () => {
  const source = createWorkbookSession({rows: 20, cols: 10}, () => {}), target = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await source.pasteText("=1+2"); source.copySelection();
  await target.pasteText("Local"); target.cutSelection(); const clipboard = target.snapshot().clipboard;
  target.selectCell(id, {row: 3, col: 2});
  expect((await target.pasteSpecialDocuments(JSON.parse(JSON.stringify(source.exportClipboardDocuments())), options)).status).toBe("committed");
  expect(target.snapshot().clipboard).toBe(clipboard); expect(target.snapshot().workbook.cell(id, {row: 3, col: 2})?.value).toEqual({kind: "number", value: 3});
  const before = target.snapshot();
  expect((await target.pasteSpecialDocuments([{}], options)).status).toBe("rejected"); expect(target.snapshot()).toBe(before);
  source.dispose(); target.dispose();
});

it("completes an unchanged paste selection without adding history", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  session.select(id, {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 0, 1)]}); session.copySelection();
  session.selectCell(id, {row: 3, col: 2}); const depth = session.snapshot().history.undoDepth;
  expect((await session.pasteSpecial(options)).status).toBe("unchanged");
  expect(session.snapshot().selection.ranges).toEqual([range(3, 2, 3, 3)]); expect(session.snapshot().history.undoDepth).toBe(depth);
  session.dispose();
});

it("normalizes width options and clips completion rows while growing columns", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "sheet.setDimensions", sheetId: id, axis: "column", writes: [{index: 0, size: 144}]});
  session.select(id, {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 2, 1)]}); session.copySelection();
  session.selectCell(id, {row: 19, col: 9});
  expect((await session.pasteSpecial({...options, mode: "column-width", transpose: true, skipBlanks: true, operation: "divide"})).status).toBe("committed");
  expect(session.snapshot().selection.ranges).toEqual([range(19, 9, 19, 10)]);
  expect(session.snapshot().workbook.document().sheets[id]).toMatchObject({gridRows: 20, gridCols: 11, columnWidths: {9: 144}});
  session.dispose();
});

it("rejects empty and editing states without modifying workbook or clipboard", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  expect(await session.pasteSpecial(options)).toMatchObject({status: "rejected", code: "clipboardEmpty"});
  session.copySelection(); session.beginEdit(); const before = session.snapshot();
  expect(await session.pasteSpecial(options)).toMatchObject({status: "rejected", code: "editingUnavailable"});
  expect(await session.pasteSpecialDocuments([], options)).toMatchObject({status: "rejected", code: "editingUnavailable"});
  expect(session.snapshot()).toBe(before); session.dispose();
});
