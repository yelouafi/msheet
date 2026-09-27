import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../../workbook-session";

it("orders Find results by rows or columns and wraps Find Next", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const sheetId = "sheet-1", otherSheetId = "sheet-2";
  try {
    expect((await session.createSheet("Sheet2")).status).toBe("committed");
    expect((await session.execute({kind: "sheet.rename", sheetId: otherSheetId, name: "Archive"})).status).toBe("committed");
    for (const [target, row, col] of [[sheetId, 0, 0], [sheetId, 0, 2], [sheetId, 2, 0], [otherSheetId, 0, 1]] as const)
      expect((await session.execute({kind: "cells.write", sheetId: target, writes: [{row, col, input: "needle"}]})).status).toBe("committed");
    const document = session.snapshot().workbook.document();
    const loaded = loadWorkbookSession(JSON.parse(JSON.stringify(document)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      for (const subject of [session, loaded.session]) {
        subject.activateSheet(sheetId);
        expect(subject.snapshot().workbook.findCells({sheetId, query: "needle", searchBy: "rows"}).map(match => match.address))
          .toEqual(["A1", "C1", "A3"]);
        expect(subject.snapshot().workbook.findCells({sheetId, query: "needle", searchBy: "columns"}).map(match => match.address))
          .toEqual(["A1", "A3", "C1"]);
        const history = subject.snapshot().history;
        expect(subject.selectFindMatch({sheetId, row: 0, col: 0})).toBe(true);
        expect(subject.findNext({query: "needle"})).toMatchObject({ok: true, match: {sheetId, address: "C1"}});
        expect(subject.selectFindMatch({sheetId, row: 0, col: 0})).toBe(true);
        expect(subject.findNext({query: "needle", searchBy: "columns"})).toMatchObject({ok: true, match: {sheetId, address: "A3"}});
        expect(subject.selectFindMatch({sheetId, row: 2, col: 0})).toBe(true);
        expect(subject.findNext({query: "needle"})).toMatchObject({ok: true, match: {sheetId, address: "A1"}});
        expect(subject.selectFindMatch({sheetId, row: 2, col: 0})).toBe(true);
        expect(subject.findNext({query: "needle", within: "workbook"})).toMatchObject({
          ok: true, match: {sheetId: otherSheetId, address: "B1", label: "Archive!B1"},
        });
        expect(subject.snapshot().activeSheetId).toBe(otherSheetId);
        expect(subject.snapshot().selection.activeCell).toEqual({row: 0, col: 1});
        const beforeMissing = subject.snapshot();
        expect(subject.findNext({query: "missing", within: "workbook"})).toEqual({ok: false, code: "noMatch"});
        expect(subject.snapshot()).toBe(beforeMissing);
        expect(subject.snapshot().history).toBe(history);
        expect(subject.snapshot().workbook.document()).toEqual(document);
      }
    } finally {loaded.session.dispose();}
  } finally {session.dispose();}
});
