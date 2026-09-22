import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";

const sheetId = "sheet-1";
it("accepts a single transport above eight million characters with one atomic history entry", async () => {
  const session = createWorkbookSession({rows: 1, cols: 1}, () => {});
  try {
    // Quoted, long literal fields exercise transport size independently of
    // formula evaluation while retaining a late formula dependency.
    const value = 'regulatory "publication" metadata '.repeat(28);
    const field = '"' + value.replaceAll('"', '""') + '"';
    const text = Array.from({length: 9_989}, (_, row) => `${row}\t${field}`).join("\n") + '\t=A1+1';
    expect(text.length).toBeGreaterThan(8_000_000);
    expect(text.length).toBeLessThan(16_000_000);
    const before = session.snapshot();
    expect(await session.pasteText(text)).toMatchObject({status: "committed"});
    const after = session.snapshot();
    expect(after.history.undoDepth).toBe(1);
    expect(after.workbook.sheet(sheetId)).toMatchObject({rows: 9_989, columns: 3});
    for (const row of [0, 4_999, 9_988]) {
      expect(after.workbook.cell(sheetId, {row, col: 0})?.value).toEqual({kind: "number", value: row});
      expect(after.workbook.cell(sheetId, {row, col: 1})?.input).toBe(value);
    }
    expect(after.workbook.cell(sheetId, {row: 9_988, col: 2})?.value).toEqual({kind: "number", value: 1});
    expect(after.selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 9_988, col: 2}}]);
    expect(await session.undo()).toMatchObject({status: "committed"});
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(await session.redo()).toMatchObject({status: "committed"});
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {session.dispose();}
}, 30_000);

it("rejects over-limit transport before changing workbook, selection, clipboard or history", async () => {
  const session = createWorkbookSession({}, () => {});
  try {
    expect((await session.pasteText("retained")).status).toBe("committed");
    session.copySelection();
    const before = session.snapshot();
    expect(await session.pasteText("x".repeat(16_000_001))).toMatchObject({status: "rejected", code: "clipboardLimit"});
    expect(session.snapshot()).toBe(before);
  } finally {session.dispose();}
});
