import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../../workbook-session";

it("returns current regions, used ranges, and last used cells", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    for (const [row, col, input] of [[0, 0, "Region"], [0, 1, "Value"], [1, 0, "North"], [1, 1, "10"], [0, 3, "Separated"]] as const)
      expect((await session.execute({kind: "cells.write", sheetId, writes: [{row, col, input}]})).status).toBe("committed");
    expect((await session.execute({kind: "cells.format", sheetId, writes: [{row: 7, col: 4, format: {bold: true}}]})).status).toBe("committed");
    // Horizontal edge at row10 with start ownership is the bottom of row9.
    expect((await session.execute({kind: "cells.borders", sheetId, writes: [{row: 9, col: 8, side: "bottom",
      style: {color: "#111827", lineStyle: "solid", width: 1}}]})).status).toBe("committed");
    const document = session.snapshot().workbook.document();
    const loaded = loadWorkbookSession(JSON.parse(JSON.stringify(document)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      for (const subject of [session, loaded.session]) {
        const snapshot = subject.snapshot().workbook, history = subject.snapshot().history;
        expect(snapshot.currentRegion(sheetId, {row: 1, col: 1})).toEqual({start: {row: 0, col: 0}, end: {row: 1, col: 1}});
        expect(snapshot.usedRange(sheetId)).toEqual({start: {row: 0, col: 0}, end: {row: 9, col: 8}});
        expect(snapshot.usedRange(sheetId)?.end).toEqual({row: 9, col: 8});
        expect(subject.goToLastCell()).toEqual({ok: true, sheetId, range: {start: {row: 9, col: 8}, end: {row: 9, col: 8}}});
        expect(subject.snapshot().selection.activeCell).toEqual({row: 9, col: 8});
        expect(subject.snapshot().history).toBe(history);
        expect(subject.snapshot().workbook.document()).toEqual(document);
      }
    } finally {loaded.session.dispose();}
  } finally {session.dispose();}
});

it("returns single-cell current regions and no last used cell for an empty sheet", () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  try {
    const document = session.snapshot().workbook.document();
    const loaded = loadWorkbookSession(JSON.parse(JSON.stringify(document)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      for (const subject of [session, loaded.session]) {
        const history = subject.snapshot().history;
        // The session owns the blank-cell fallback for current-region selection.
        expect(subject.selectCurrentRegion()).toEqual({ok: true, sheetId, range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}});
        expect(subject.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]);
        expect(subject.snapshot().workbook.usedRange(sheetId)).toBeNull();
        expect(subject.snapshot().workbook.usedRange(sheetId)?.end ?? null).toBeNull();
        expect(subject.goToLastCell()).toEqual({ok: false, code: "noUsedCell"});
        expect(subject.snapshot().history).toBe(history);
        expect(subject.snapshot().workbook.document()).toEqual(document);
      }
    } finally {loaded.session.dispose();}
  } finally {session.dispose();}
});
