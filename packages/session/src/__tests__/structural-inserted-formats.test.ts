import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";

it("inserts disjoint whole rows using each original preceding row and one history entry", async () => {
  const session = createWorkbookSession({rows: 10, cols: 5}, error => {throw error;}), sheetId = "sheet-1";
  try {
    expect((await session.execute({kind: "cells.format", sheetId, writes: [
      {row: 1, col: 0, format: {bold: true}}, {row: 4, col: 1, format: {italic: true}},
    ]})).status).toBe("committed");
    session.select(sheetId, {activeCell: {row: 2, col: 0}, ranges: [
      {start: {row: 2, col: 0}, end: {row: 2, col: 4}}, {start: {row: 5, col: 0}, end: {row: 5, col: 4}},
    ]});
    session.clearHistory(); const before = session.snapshot().workbook.document();
    expect((await session.execute({kind: "session.spliceSelection", axis: "row", operation: "insertBefore"})).status).toBe("committed");
    const after = session.snapshot();
    expect(after.workbook.authoredFormat(sheetId, {row: 2, col: 0})).toEqual({bold: true});
    expect(after.workbook.authoredFormat(sheetId, {row: 6, col: 1})).toEqual({italic: true});
    expect(after.workbook.document().sheets[sheetId].cells).toEqual([
      {row: 1, col: 0, data: {content: {kind: "literal", input: "", value: null}, format: {bold: true}}},
      {row: 2, col: 0, data: {content: {kind: "literal", input: "", value: null}, format: {bold: true}}},
      {row: 5, col: 1, data: {content: {kind: "literal", input: "", value: null}, format: {italic: true}}},
      {row: 6, col: 1, data: {content: {kind: "literal", input: "", value: null}, format: {italic: true}}},
    ]);
    expect(after.selection.ranges).toEqual([
      {start: {row: 2, col: 0}, end: {row: 2, col: 4}}, {start: {row: 6, col: 0}, end: {row: 6, col: 4}},
    ]);
    expect(after.history).toMatchObject({undoDepth: 1, redoDepth: 0});
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {session.dispose();}
});
