import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession} from "../runtime";
import {expectCopiedCommentThread} from "./helpers/copied-comment-thread";
const sheetId = "sheet-1";
const create = () => createWorkbookSession({rows: 10, cols: 10}, error => {throw error;});
it("imports the original rich exported source as an owned clipboard capture", async () => {
  const s = create();
  try {
    const personId = "11111111-1111-4111-8111-111111111111";
    const thread = {persons: [{id: personId, displayName: "Ada"}], comments: [{id: "22222222-2222-4222-8222-222222222222", personId, createdAt: "2026-08-22T10:00:00.000Z", text: "Review", mentions: [{id: "33333333-3333-4333-8333-333333333333", personId, startIndex: 0, length: 3}]}]};
    const iconSet = {iconSet: "3Arrows" as const, iconIndex: 2, showValue: false};
    const format = {align: "center" as const, bold: true};
    const hyperlink = {kind: "range" as const, sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 2}}};
    await s.pasteText("source");
    const beforeDerived = s.snapshot();
    expect(await s.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format: {...format, iconSet}}]} as never)).toMatchObject({status: "rejected"});
    expect(s.snapshot().workbook).toBe(beforeDerived.workbook); expect(s.snapshot().history).toEqual(beforeDerived.history);
    expect(await s.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 0, format}]})).toMatchObject({status: "committed"});
    await s.execute({kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, hyperlink, note: {author: "Ada", text: "Review"}, commentThread: thread}]});
    s.goTo("A1"); s.copySelection(); const payload = structuredClone(s.exportClipboardDocuments()!);
    s.goTo("D4"); const before = s.snapshot();
    const invalid = structuredClone(payload);
    Object.assign(invalid[0].sheet.cells[0].data.format!, {iconSet});
    expect(await s.pasteClipboardDocuments(invalid)).toMatchObject({status: "rejected", code: "invalidClipboardDocument"});
    expect(s.snapshot()).toBe(before);
    const pending = s.pasteClipboardDocuments(payload);
    // Changing caller-owned data after submission must not alter the import.
    (payload[0].sheet.cells[0].data as {note: {text: string}}).note.text = "changed by caller";
    expect(await pending).toMatchObject({status: "committed"});
    const pasted = s.snapshot().workbook.cell(sheetId, {row: 3, col: 3});
    expect(pasted).toMatchObject({input: "source", format, hyperlink, note: {author: "Ada", text: "Review"}});
    expectCopiedCommentThread(pasted?.commentThread, thread);
    expect(s.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.commentThread).toEqual(thread);
    const after = s.snapshot().workbook.document();
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document());
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after);
  } finally {s.dispose();}
});
