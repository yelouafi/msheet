import {afterEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Fill contracts must not load the legacy workbook engine");});
vi.mock("../SpreadsheetSession", () => {throw Error("Fill contracts must use the current session");});
import {getCellBorderStyle} from "@msheet/core/borders";
import {createWorkbookSession, type WorkbookSession} from "../runtime";
import {getWorkbookToolbarFillReadModel} from "../workbook-toolbar-fill";
const sheetId = "sheet-1", sessions: WorkbookSession[] = [];
const range = (start: number, end = start, col = 0, endCol = col) => ({start: {row: start, col}, end: {row: end, col: endCol}});
function setup() {const session = createWorkbookSession({rows: 30, cols: 12}, error => {throw error;}); sessions.push(session); return session;}
afterEach(() => {for (const session of sessions.splice(0)) session.dispose();});
function select(session: WorkbookSession, selected: ReturnType<typeof range>) {session.select(sheetId, {activeCell: selected.start, ranges: [selected]});}
const fill = (session: WorkbookSession) => session.fillSelection({kind: "copy", direction: "down"});
const value = (session: WorkbookSession, row: number, col = 0) => session.snapshot().workbook.cell(sheetId, {row, col})?.value;
async function list(session: WorkbookSession, start: number, end: number, values: string[]) {
  expect((await session.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range(start, end)],
    condition: {kind: "list", source: {kind: "literal", values}}, invalidBehavior: "reject", allowBlank: false}})).status).toBe("committed");
}
async function history(session: WorkbookSession, run: () => Promise<unknown>) {
  const before = session.snapshot(); await run(); const after = session.snapshot();
  expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
  expect((await session.undo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect((await session.redo())?.status).toBe("committed"); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
}
it("owns directional availability and preserves the selected range", async () => {
  const session = setup(); await session.pasteText("Seed"); select(session, range(0, 2, 0, 1));
  const model = getWorkbookToolbarFillReadModel(session.snapshot()), before = session.snapshot().selection;
  expect(model.directions.map(({direction, enabled}) => ({direction, enabled}))).toEqual([
    {direction: "down", enabled: true}, {direction: "up", enabled: true}, {direction: "left", enabled: true}, {direction: "right", enabled: true}]);
  expect((await session.execute(model.directions[0].command)).status).toBe("committed");
  expect(value(session, 2)).toBe("Seed"); expect(session.snapshot().selection).toEqual(before);
});
it("records one semantic history entry and restores the entire fill on undo/redo", async () => {
  const session = setup(); await session.pasteText("=10+$B$1\t10"); select(session, range(0, 3));
  await history(session, async () => {expect((await fill(session)).status).toBe("committed");
    expect(session.snapshot().workbook.cell(sheetId, {row: 3, col: 0})?.input).toBe("=10+$B$1");});
  expect(value(session, 1)).toEqual({kind: "number", value: 20}); expect(value(session, 3)).toEqual({kind: "number", value: 20});
});
it("provides dialog defaults and executes one controlled series transaction", async () => {
  const session = setup(); await session.pasteText("2026-08-14"); select(session, range(0, 4));
  expect(getWorkbookToolbarFillReadModel(session.snapshot()).series).toMatchObject({defaultDirection: "down", defaultSeriesType: "date", enabled: true, rangeLabel: "A1:A5", step: 1});
  await history(session, async () => {expect((await session.fillSelection({kind: "series", direction: "down", seriesType: "weekday", step: 1, stopValue: "2026-08-18"})).status).toBe("committed");});
  expect(value(session, 1)).toEqual({kind: "number", value: 46251}); expect(value(session, 2)).toEqual({kind: "number", value: 46252}); expect(value(session, 3)).toBeUndefined();
});
it("disables fills for a one-cell, actively edited or merged selection", async () => {
  const session = setup(); expect(getWorkbookToolbarFillReadModel(session.snapshot()).enabled).toBe(false);
  const single = session.snapshot(); expect((await fill(session)).status).toBe("unchanged"); expect(session.snapshot()).toBe(single);
  select(session, range(0, 2)); session.beginEdit("draft");
  expect(getWorkbookToolbarFillReadModel(session.snapshot()).directions.every(option => !option.enabled)).toBe(true);
  const before = session.snapshot(); expect((await fill(session)).status).toBe("rejected"); expect(session.snapshot()).toBe(before); session.cancelEdit();
  expect((await session.execute({kind: "cells.merge", sheetId, range: range(1, 2), mode: "all", coveredContent: "reject"})).status).toBe("committed");
  expect(getWorkbookToolbarFillReadModel(session.snapshot())).toMatchObject({enabled: false, hasMerge: true});
  expect((await fill(session)).status).toBe("rejected");
});
it("copies border-only formatting with one undo and redo operation", async () => {
  const session = setup(); await session.execute({kind: "cells.borders", sheetId, writes: [
    {row: 0, col: 0, side: "top", style: {color: "#ef4444", width: 3, lineStyle: "solid"}},
    {row: 1, col: 0, side: "right", style: {color: "#2563eb", width: 1, lineStyle: "dashed"}}]});
  select(session, range(0, 1)); await history(session, async () => {expect((await fill(session)).status).toBe("committed");});
  const edges = session.snapshot().workbook.sheet(sheetId).borderEdges;
  expect(getCellBorderStyle(edges, 1, 0, "top")).toMatchObject({color: "#ef4444", width: 3});
  expect(getCellBorderStyle(edges, 1, 0, "right")).toBeUndefined();
});
it("keeps table metadata coherent and undoes the table fill as one snapshot", async () => {
  const session = setup(); await session.pasteText("Value\tDouble\n3\t=A2*2\n4\t");
  expect((await session.execute({kind: "table.create", sheetId, name: "FillTable", start: {row: 0, col: 0}, end: {row: 2, col: 1}})).status).toBe("committed");
  const table = session.snapshot().workbook.tables["table-1"]; select(session, range(1, 2, 1));
  await history(session, async () => {expect((await fill(session)).status).toBe("committed");
    expect(value(session, 2, 1)).toEqual({kind: "number", value: 8});
    expect(session.snapshot().workbook.tables[table.id].range).toEqual(table.range);});
});
it("does not record history or modify destination rules and borders when validation rejects a fill", async () => {
  const session = setup(); await session.pasteText("North"); await list(session, 0, 0, ["South"]); await list(session, 1, 1, ["East"]);
  await session.execute({kind: "cells.borders", sheetId, writes: [
    {row: 0, col: 0, side: "left", style: {color: "#ef4444", width: 3, lineStyle: "solid"}},
    {row: 1, col: 0, side: "left", style: {color: "#2563eb", width: 1, lineStyle: "dashed"}}]});
  select(session, range(0, 1)); const before = session.snapshot();
  expect((await fill(session)).status).toBe("rejected");
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(session.snapshot().history).toEqual(before.history);
  expect(value(session, 1)).toBeUndefined();
  expect(session.snapshot().workbook.dataValidation(sheetId, {row: 1, col: 0})?.rule.condition).toMatchObject({kind: "list", source: {kind: "literal", values: ["East"]}});
  expect(getCellBorderStyle(session.snapshot().workbook.sheet(sheetId).borderEdges, 1, 0, "left")).toMatchObject({color: "#2563eb", width: 1, lineStyle: "dashed"});
});
it("copies validation and restores prior destination rules with fill undo/redo", async () => {
  const session = setup(); await session.pasteText("Seed"); await list(session, 0, 0, ["Seed"]); await list(session, 1, 2, ["Previous"]);
  select(session, range(0, 2)); await history(session, async () => {expect((await fill(session)).status).toBe("committed");});
  expect(session.snapshot().workbook.dataValidation(sheetId, {row: 2, col: 0})?.rule.condition).toMatchObject({kind: "list", source: {kind: "literal", values: ["Seed"]}});
});
