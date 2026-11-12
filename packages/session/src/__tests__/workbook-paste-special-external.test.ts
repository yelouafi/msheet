import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookPasteSpecialReadModel} from "../workbook-paste-special";
const id = "sheet-1", options = {mode: "values" as const, operation: "none" as const, skipBlanks: false, transpose: false};
async function documents() {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("3\t=A1*2"); session.copySelection();
  const result = JSON.parse(JSON.stringify(session.exportClipboardDocuments())); session.dispose(); return result;
}
it("retains imported content for Paste Special without creating a foreign grid overlay", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  expect((await session.pasteClipboardDocuments(await documents())).status).toBe("committed");
  expect(session.snapshot().clipboard).toBeNull(); expect(getWorkbookPasteSpecialReadModel(session.snapshot()).enabled).toBe(true);
  await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "99"}]}); session.goTo("C4");
  expect((await session.pasteSpecial(options)).status).toBe("committed");
  expect(session.snapshot().workbook.cell(id, {row: 3, col: 3})?.value).toEqual({kind: "number", value: 6});
  expect(session.snapshot().clipboard).toBeNull(); session.dispose();
});
it("prefers the last successful external paste over an older local capture, until the next copy", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("Local"); session.copySelection(); const local = session.snapshot().clipboard;
  session.goTo("C4"); await session.pasteClipboardDocuments(await documents());
  expect(session.snapshot().clipboard).toBe(local); expect(session.snapshot().pasteSpecialClipboard).not.toBe(local);
  session.goTo("C6"); await session.pasteSpecial(options);
  expect(session.snapshot().workbook.cellEditorInput(id, {row: 5, col: 3})).toBe("6");
  session.goTo("A1"); session.copySelection(); session.goTo("C8"); await session.pasteSpecial(options);
  expect(session.snapshot().workbook.cell(id, {row: 7, col: 2})?.value).toBe("Local"); session.dispose();
});
it("does not replace newer local copy or clear state when an imported paste was queued", async () => {
  const data = await documents(), session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const pending = session.pasteClipboardDocuments(data); session.copySelection();
  const newer = session.snapshot().clipboard;
  await pending; expect(session.snapshot().pasteSpecialClipboard).toBe(newer);
  const second = session.pasteClipboardDocuments(data); session.clearClipboard();
  await second; expect(session.snapshot().pasteSpecialClipboard).toBeNull(); session.dispose();
});
it("retains the previous successful source after a rejected import and updates unchanged imports", async () => {
  const data = await documents(), session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteClipboardDocuments(data); const previous = session.snapshot().pasteSpecialClipboard;
  await session.pasteClipboardDocuments([{}]); expect(session.snapshot().pasteSpecialClipboard).toBe(previous);
  session.goTo("A1"); session.clearClipboard();
  expect((await session.pasteClipboardDocuments(data)).status).toBe("unchanged");
  expect(getWorkbookPasteSpecialReadModel(session.snapshot()).enabled).toBe(true);
  session.dispose();
});
it("plain-text paste never falls back to a stale rich source", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("Local"); session.copySelection();
  session.goTo("C4"); await session.pasteClipboardDocuments(await documents());
  session.goTo("C6"); await session.pasteText("External text");
  expect(session.snapshot().pasteSpecialClipboard).toBeNull(); expect(await session.pasteSpecial(options)).toMatchObject({status: "rejected", code: "clipboardEmpty"});
  session.goTo("A1"); session.copySelection(); expect(getWorkbookPasteSpecialReadModel(session.snapshot()).enabled).toBe(true);
  session.dispose();
});
