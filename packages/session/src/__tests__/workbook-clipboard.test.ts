import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {parseTSV} from "../clipboard-text";
const id = "sheet-1";
it("bounds fragmented and widely separated copies before replacing the previous capture", async () => {
  const session = createWorkbookSession({rows: 300_000, cols: 10}, () => {});
  session.copySelection();
  const previous = session.snapshot().clipboard;
  for (const ranges of [
    Array.from({length: 1025}, (_, i) => ({start: {row: i * 2, col: 0}, end: {row: i * 2, col: 0}})),
    [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}, {start: {row: 299_999, col: 0}, end: {row: 299_999, col: 0}}],
  ]) {
    session.select(id, {activeCell: {row: 0, col: 0}, ranges});
    expect(session.copySelection()).toMatchObject({status: "rejected", code: "clipboardLimit"});
    expect(session.snapshot().clipboard).toBe(previous);
  }
  session.dispose();
});
it("returns bounded copy-time TSV with calculated values and escaped literal text", async () => {
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {});
  await session.pasteText('3\t=A1*2\tTRUE\t=1/0\n"line\nwith\ttab"\t"quote""text"\t\t');
  const copied = session.copySelection();
  if (copied.status !== "copied") throw new Error(copied.message);
  expect(parseTSV(copied.text)).toEqual([["3", "6", "TRUE", "#DIV/0!"], ["line\nwith\ttab", 'quote"text', "", ""]]);
  await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "99"}]});
  expect(parseTSV(copied.text)[0][1]).toBe("6");
  const clipboard = session.snapshot().clipboard;
  await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 5, col: 0, input: "x".repeat(8_000_001)}]});
  await session.selectCell(id, {row: 5, col: 0});
  expect(session.copySelection()).toMatchObject({status: "rejected", code: "clipboardLimit"});
  expect(session.snapshot().clipboard).toBe(clipboard);
  session.dispose();
});
it("selects an unchanged paste without history and leaves a rejected paste completely unchanged", async () => {
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {});
  await session.pasteText("A\tB"); session.copySelection();
  await session.selectCell(id, {row: 0, col: 0});
  const depth = session.snapshot().history.undoDepth;
  expect((await session.pasteClipboard()).status).toBe("unchanged");
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 0, col: 1}}]);
  expect(session.snapshot().history.undoDepth).toBe(depth);
  await session.execute({kind: "cells.merge", sheetId: id, range: {start: {row: 5, col: 0}, end: {row: 5, col: 1}}, mode: "all", coveredContent: "reject"});
  await session.selectCell(id, {row: 5, col: 0});
  const before = session.snapshot();
  expect((await session.pasteClipboard()).status).toBe("rejected");
  expect(session.snapshot()).toBe(before);
  session.dispose();
});
it("copies without workbook history and repeatedly pastes captured rich content with one selection/history change", async () => {
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {});
  await session.pasteText("3\t=A1*2");
  await session.execute({kind: "cells.annotate", sheetId: id, writes: [{row: 0, col: 0, note: {author: "Ada", text: "Copied"}}]});
  const before = session.snapshot();
  expect(session.copySelection().status).toBe("copied");
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toEqual(before.history);
  expect(session.snapshot().clipboard).toMatchObject({mode: "copy", sheetId: id, rows: 1, cols: 2});
  await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "99"}]});
  session.selectCell(id, {row: 3, col: 2});
  const selectionBefore = session.snapshot().selection, depth = session.snapshot().history.undoDepth;
  expect((await session.pasteClipboard()).status).toBe("committed");
  expect(session.snapshot().workbook.cell(id, {row: 3, col: 2})).toMatchObject({value: {kind: "number", value: 3}, note: {text: "Copied"}});
  expect(session.snapshot().workbook.cell(id, {row: 3, col: 3})).toMatchObject({input: "=C4*2", value: {kind: "number", value: 6}});
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 3, col: 2}, end: {row: 3, col: 3}}]);
  expect(session.snapshot().history.undoDepth).toBe(depth + 1);
  await session.undo(); expect(session.snapshot().selection).toEqual(selectionBefore);
  expect(session.snapshot().clipboard).not.toBeNull();
  expect((await session.execute({kind: "session.pasteClipboard"})).status).toBe("committed");
  session.clearClipboard(); expect(session.snapshot().clipboard).toBeNull();
  expect(await session.pasteClipboard()).toMatchObject({status: "rejected", code: "clipboardEmpty"});
  session.dispose();
});
it("keeps queued paste content and location while respecting newer navigation and clipboard changes", async () => {
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {});
  await session.pasteText("Old\tCopy"); session.copySelection();
  session.selectCell(id, {row: 3, col: 0});
  const pending = session.pasteClipboard();
  session.clearClipboard(); session.selectCell(id, {row: 9, col: 9});
  expect((await pending).status).toBe("committed");
  expect(session.snapshot().selection.activeCell).toEqual({row: 9, col: 9});
  expect(session.snapshot().workbook.cell(id, {row: 3, col: 0})?.value).toBe("Old");
  expect(session.snapshot().clipboard).toBeNull();
  session.dispose();
});
it("rejects copy/paste while editing and preserves the clipboard after a failed copy", async () => {
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {});
  await session.pasteText("Saved"); session.copySelection();
  const clipboard = session.snapshot().clipboard;
  session.beginEdit();
  expect(session.copySelection()).toMatchObject({status: "rejected", code: "editingUnavailable"});
  expect(await session.pasteClipboard()).toMatchObject({status: "rejected", code: "editingUnavailable"});
  session.cancelEdit();
  await session.execute({kind: "cells.merge", sheetId: id, range: {start: {row: 2, col: 0}, end: {row: 2, col: 1}}, mode: "all", coveredContent: "reject"});
  session.selectCell(id, {row: 2, col: 0});
  expect(session.copySelection()).toMatchObject({status: "rejected", code: "clipboardSelection"});
  expect(session.snapshot().clipboard).toBe(clipboard);
  session.dispose();
  expect(() => session.copySelection()).toThrow(/disposed/);
  await expect(session.pasteClipboard()).rejects.toThrow(/disposed/);
});

it("copies a selection union once, preserves gaps, translates formulas and undoes atomically", async () => {
  const session = createWorkbookSession({rows: 30, cols: 10}, () => {});
  await session.pasteText("3\t=A1*2\nsecret\tsecret\n7\t=A3*2");
  session.select(id, {activeCell: {row: 0, col: 0}, ranges: [
    {start: {row: 2, col: 1}, end: {row: 2, col: 0}},
    {start: {row: 0, col: 0}, end: {row: 0, col: 1}},
    {start: {row: 0, col: 1}, end: {row: 0, col: 1}},
  ]});
  const copied = session.copySelection();
  if (copied.status !== "copied") throw new Error(copied.message);
  expect(copied.clipboard.ranges).toHaveLength(2);
  expect(parseTSV(copied.text)).toEqual([["3", "6"], ["", ""], ["7", "14"]]);
  await session.execute({kind: "cells.write", sheetId: id, writes: [
    {row: 0, col: 0, input: "99"}, {row: 6, col: 2, input: "keep gap"}, {row: 6, col: 3, input: "=1+1"},
  ]});
  session.selectCell(id, {row: 5, col: 2});
  const before = session.snapshot(), gap = before.workbook.cell(id, {row: 6, col: 3});
  expect((await session.pasteClipboard()).status).toBe("committed");
  const after = session.snapshot();
  expect(after.workbook.cell(id, {row: 5, col: 2})?.value).toMatchObject({value: 3});
  expect(after.workbook.cell(id, {row: 5, col: 3})?.input).toBe("=C6*2");
  expect(after.workbook.cell(id, {row: 7, col: 3})?.input).toBe("=C8*2");
  expect(after.workbook.cell(id, {row: 7, col: 3})?.value).toMatchObject({value: 14});
  expect(after.workbook.cell(id, {row: 6, col: 2})?.value).toBe("keep gap");
  expect(after.workbook.cell(id, {row: 6, col: 3})).toEqual(gap);
  expect(after.selection.ranges).toEqual([
    {start: {row: 5, col: 2}, end: {row: 5, col: 3}}, {start: {row: 7, col: 2}, end: {row: 7, col: 3}},
  ]);
  expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  await session.undo();
  expect(session.snapshot().workbook.cell(id, {row: 5, col: 2})).toBeUndefined();
  expect(session.snapshot().selection).toEqual(before.selection);
  await session.redo();
  expect(session.snapshot().selection).toEqual(after.selection);
  expect(session.snapshot().workbook.cell(id, {row: 7, col: 3})).toEqual(after.workbook.cell(id, {row: 7, col: 3}));
  session.dispose();
});

it("rejects a multi-range paste atomically when a later target intersects a merge", async () => {
  const session = createWorkbookSession({rows: 30, cols: 10}, () => {});
  await session.pasteText("first\nunused\nlast");
  session.select(id, {activeCell: {row: 0, col: 0}, ranges: [
    {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, {start: {row: 2, col: 0}, end: {row: 2, col: 0}},
  ]});
  expect(session.copySelection().status).toBe("copied");
  await session.execute({kind: "cells.merge", sheetId: id, range: {start: {row: 7, col: 2}, end: {row: 7, col: 3}}, mode: "all", coveredContent: "reject"});
  session.selectCell(id, {row: 5, col: 2});
  const before = session.snapshot();
  expect((await session.pasteClipboard()).status).toBe("rejected");
  expect(session.snapshot()).toBe(before);
  expect(session.snapshot().workbook.cell(id, {row: 5, col: 2})).toBeUndefined();
  session.dispose();
});

it("moves cut content and dependents once, consumes the cut, and preserves undo/redo", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("3\t=A1*2");
  await session.selectCell(id, {row: 0, col: 0});
  expect(session.cutSelection()).toMatchObject({status: "cut", text: "3", clipboard: {mode: "cut"}});
  await session.selectCell(id, {row: 2, col: 0});
  const before = session.snapshot();
  expect((await session.pasteClipboard()).status).toBe("committed");
  const after = session.snapshot();
  expect(after.clipboard).toBeNull();
  expect(after.workbook.cell(id, {row: 0, col: 0})).toBeUndefined();
  expect(after.workbook.cell(id, {row: 2, col: 0})?.value).toMatchObject({value: 3});
  expect(after.workbook.cell(id, {row: 0, col: 1})?.input).toBe("=A3*2");
  expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  await session.undo();
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  await session.redo();
  expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  expect(session.snapshot().clipboard).toBeNull();
  session.dispose();
});
it("rejects cut sources changed by earlier queued work and repeated queued pastes", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("3");
  const edit = session.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "9"}]});
  session.cutSelection();
  const pasted = session.pasteClipboard();
  await edit;
  expect(await pasted).toMatchObject({status: "rejected", code: "staleCutSource"});
  expect(session.snapshot().workbook.cell(id, {row: 0, col: 0})?.value).toMatchObject({value: 9});
  session.cutSelection();
  await session.selectCell(id, {row: 2, col: 0});
  const first = session.pasteClipboard(), second = session.pasteClipboard();
  expect((await first).status).toBe("committed");
  expect(await second).toMatchObject({status: "rejected", code: "staleCutSource"});
  expect(session.snapshot().workbook.cell(id, {row: 2, col: 0})?.value).toMatchObject({value: 9});
  expect(session.snapshot().clipboard).toBeNull();
  session.dispose();
});
it("preserves a newer clipboard capture when an earlier cut paste completes", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("3\tkeep");
  await session.selectCell(id, {row: 0, col: 0}); session.cutSelection();
  await session.selectCell(id, {row: 2, col: 0});
  const pending = session.pasteClipboard();
  session.select(id, {activeCell: {row: 0, col: 1}, ranges: [{start: {row: 0, col: 1}, end: {row: 0, col: 1}}]});
  session.copySelection(); const clipboard = session.snapshot().clipboard;
  expect((await pending).status).toBe("committed");
  expect(session.snapshot().clipboard).toBe(clipboard);
  expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 1});
  session.dispose();
});
it("consumes exact self cuts without history and preserves clipboard on invalid fragmented cut", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("3"); session.cutSelection();
  const depth = session.snapshot().history.undoDepth;
  expect((await session.pasteClipboard()).status).toBe("unchanged");
  expect(session.snapshot().clipboard).toBeNull();
  expect(session.snapshot().history.undoDepth).toBe(depth);
  session.copySelection(); const previous = session.snapshot().clipboard;
  session.select(id, {activeCell: {row: 0, col: 0}, ranges: [
    {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, {start: {row: 2, col: 0}, end: {row: 2, col: 0}}]});
  expect(session.cutSelection()).toMatchObject({status: "rejected", code: "clipboardSelection"});
  expect(session.snapshot().clipboard).toBe(previous);
  session.dispose();
});
