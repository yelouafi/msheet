import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
const sheetId = "sheet-1";
async function fixture() {
  const source = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await source.pasteText("=B1+1\t3\nsecret\tsecret\n=B3+2\t5");
  source.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [
    {start: {row: 0, col: 0}, end: {row: 0, col: 1}}, {start: {row: 2, col: 0}, end: {row: 2, col: 1}},
  ]});
  expect(source.copySelection().status).toBe("copied");
  return {source, documents: JSON.parse(JSON.stringify(source.exportClipboardDocuments()))};
}
it("pastes portable multi-area formulas atomically and preserves gaps and exact undo", async () => {
  const {source, documents} = await fixture(), target = createWorkbookSession({rows: 20, cols: 10}, () => {});
  expect(JSON.stringify(documents)).not.toContain("secret");
  await target.execute({kind: "cells.write", sheetId, writes: [{row: 5, col: 2, input: "gap"}]});
  target.selectCell(sheetId, {row: 4, col: 2}); const before = target.snapshot();
  expect((await target.pasteClipboardDocuments(documents)).status).toBe("committed");
  expect(target.snapshot().workbook.cell(sheetId, {row: 4, col: 2})?.input).toBe("=D5+1");
  expect(target.snapshot().workbook.cell(sheetId, {row: 6, col: 2})?.input).toBe("=D7+2");
  expect(target.snapshot().workbook.cell(sheetId, {row: 5, col: 2})?.input).toBe("gap");
  expect(target.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
  expect(target.snapshot().selection.ranges).toEqual([
    {start: {row: 4, col: 2}, end: {row: 4, col: 3}}, {start: {row: 6, col: 2}, end: {row: 6, col: 3}},
  ]);
  await target.undo(); expect(target.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(source.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("=B1+1");
  source.dispose(); target.dispose();
});
it("rejects malformed regions and rolls back every area when a later destination rejects", async () => {
  const {source, documents} = await fixture(), target = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const initial = target.snapshot();
  expect((await target.pasteClipboardDocuments([...documents, documents[0]])).status).toBe("rejected");
  const invalid = structuredClone(documents); invalid[1].sheet.name = "Different";
  expect((await target.pasteClipboardDocuments(invalid)).status).toBe("rejected");
  expect(target.snapshot()).toBe(initial);
  await target.execute({kind: "cells.merge", sheetId, range: {start: {row: 2, col: 0}, end: {row: 2, col: 1}}, mode: "all", coveredContent: "reject"});
  const before = target.snapshot(); expect((await target.pasteClipboardDocuments(documents)).status).toBe("rejected");
  expect(target.snapshot()).toBe(before);
  source.dispose(); target.dispose();
});
it("exports a cut as portable copy content without move authority", async () => {
  const source = createWorkbookSession({}, () => {}), target = createWorkbookSession({}, () => {});
  await source.pasteText("retained"); source.cutSelection();
  expect((await target.pasteClipboardDocuments(JSON.parse(JSON.stringify(source.exportClipboardDocuments())))).status).toBe("committed");
  expect(source.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("retained");
  expect(source.snapshot().clipboard?.mode).toBe("cut");
  source.dispose(); target.dispose();
});
it("keeps shared statistical rules as one population across copied areas", async () => {
  for (const portable of [false, true]) {
    const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
    await session.pasteText("1\n100\n9");
    await session.execute({kind: "conditionalFormat.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}],
      condition: {type: "averageValues", operator: "aboveAverage"}, format: {bold: true},
    }});
    session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [
      {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, {start: {row: 2, col: 0}, end: {row: 2, col: 0}},
    ]});
    session.copySelection(); const documents = JSON.parse(JSON.stringify(session.exportClipboardDocuments()));
    session.selectCell(sheetId, {row: 4, col: 2}); const before = session.snapshot();
    expect((await (portable ? session.pasteClipboardDocuments(documents) : session.pasteClipboard())).status).toBe("committed");
    const workbook = session.snapshot().workbook, copied = workbook.document().sheets[sheetId].conditionalFormats!;
    expect(copied).toHaveLength(2);
    expect(copied[1].ranges).toEqual([{start: {row: 4, col: 2}, end: {row: 4, col: 2}}, {start: {row: 6, col: 2}, end: {row: 6, col: 2}}]);
    expect(workbook.format(sheetId, {row: 4, col: 2}).format?.bold).not.toBe(true);
    expect(workbook.format(sheetId, {row: 6, col: 2}).format?.bold).toBe(true);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    session.dispose();
  }
});
