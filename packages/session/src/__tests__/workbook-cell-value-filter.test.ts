import {expect, it, vi} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookCellValueFilterCommand} from "../workbook-cell-value-filter";
const sheetId = "sheet-1";
it.each([
  ["7", {type: "equals", value: 7}], ["TRUE", {type: "equals", value: true}],
  ["=1/0", {type: "equals", value: "#DIV/0!"}], ["", {type: "blank"}],
])("filters by the calculated value %s and restores the exact document", async (input, criterion) => {
  const onError = vi.fn(), session = createWorkbookSession({rows: 10, cols: 5}, onError);
  try {
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Header"}, {row: 1, col: 0, input}, {row: 2, col: 0, input: "other"}]});
    session.select(sheetId, {activeCell: {row: 1, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 0}}]});
    const before = session.snapshot(), command = getWorkbookCellValueFilterCommand(before)!;
    expect(command).toMatchObject({kind: "filter.set", criteria: {0: criterion}});
    expect((await session.execute(command)).status).toBe("committed");
    expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({2: true});
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(onError).not.toHaveBeenCalled();
  } finally {session.dispose();}
});
it("uses an existing region for a blank cell and disables editing/header targets", async () => {
  const session = createWorkbookSession({rows: 10, cols: 5}, () => {});
  try {
    await session.execute({kind: "filter.set", target: {kind: "range", sheetId}, range: {start: {row: 0, col: 0}, end: {row: 5, col: 1}}, criteria: {}});
    const select = (row: number) => session.select(sheetId, {activeCell: {row, col: 0}, ranges: [{start: {row, col: 0}, end: {row, col: 0}}]});
    select(3);
    expect(getWorkbookCellValueFilterCommand(session.snapshot())).toMatchObject({range: {start: {row: 0, col: 0}, end: {row: 5, col: 1}}, criteria: {0: {type: "blank"}}});
    session.beginEdit("draft"); expect(getWorkbookCellValueFilterCommand(session.snapshot())).toBeNull(); session.cancelEdit();
    select(0); expect(getWorkbookCellValueFilterCommand(session.snapshot())).toBeNull();
  } finally {session.dispose();}
});
