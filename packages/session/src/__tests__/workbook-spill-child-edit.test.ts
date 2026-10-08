import {expect, it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {createWorkbookSession} from "../workbook-session";

it("commits an edited spill child as a blocker and restores the spill through session history", async () => {
  const session = createWorkbookSession({}, () => {}), sheetId = "sheet-1";
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "={10;20;30}"}]});
    await session.selectCell(sheetId, {row: 1, col: 0});
    const before = session.snapshot().workbook.document();
    session.beginEdit("99");
    expect(session.snapshot().editing?.input).toBe("99");
    expect((await session.commitEdit())?.status).toBe("committed");
    const workbook = session.snapshot().workbook, after = workbook.document();
    expect(workbook.cell(sheetId, {row: 0, col: 0})?.value).toMatchObject({kind: "error", type: ErrorType.SPILL});
    expect(workbook.cell(sheetId, {row: 1, col: 0})).toMatchObject({input: "99", value: {kind: "number", value: 99}});
    expect(workbook.cell(sheetId, {row: 1, col: 0})?.spill).toBeUndefined();
    expect(workbook.cell(sheetId, {row: 2, col: 0})).toBeUndefined();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
    expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 0})).toMatchObject({value: {kind: "number", value: 20}, spill: {kind: "child", anchor: {row: 0, col: 0}}});
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.value).toMatchObject({kind: "error", type: ErrorType.SPILL});
  } finally {session.dispose();}
});
