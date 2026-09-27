import {afterEach, expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Go To Special must not load the legacy engine");});
vi.mock("../SpreadsheetSession", () => {throw Error("Go To Special must use the current session");});
import {createWorkbookSession, type WorkbookSession} from "../runtime";
import {executeWorkbookGoToCommand} from "../workbook-go-to-command";
const sheetId = "sheet-1", sessions: WorkbookSession[] = [];
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
function setup() {const session = createWorkbookSession({rows: 20, cols: 10}, error => {throw error;}); sessions.push(session); return session;}
function select(session: WorkbookSession, area: ReturnType<typeof range>) {session.select(sheetId, {activeCell: area.start, ranges: [area]});}
function special(session: WorkbookSession, specialKind: Parameters<typeof session.selectCellsByKind>[0] | "currentRegion" | "lastCell" | "visibleCellsOnly") {
  return executeWorkbookGoToCommand(session, {kind: "goToSpecial", specialKind});
}
afterEach(() => {for (const session of sessions.splice(0)) session.dispose();});
it("navigates the current region and distant last cell without recording workbook history", async () => {
  const session = setup();
  await session.pasteText("Region\tValue\nNorth\t10");
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 6, col: 3, input: "Tail"}]});
  select(session, range(1, 1)); const before = session.snapshot();
  expect(special(session, "currentRegion")).toEqual({ok: true});
  expect(session.snapshot().selection).toEqual({activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 1, 1)]});
  expect(special(session, "lastCell")).toEqual({ok: true});
  expect(session.snapshot().selection).toEqual({activeCell: {row: 6, col: 3}, ranges: [range(6, 3)]});
  expect(session.snapshot().recentGoToTargets).toEqual(["D7", "A1:B2"]);
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toBe(before.history);
});
it("uses the active blank cell as its region and preserves it when no last cell exists", () => {
  const session = setup(); select(session, range(2, 2));
  expect(special(session, "currentRegion")).toEqual({ok: true});
  expect(session.snapshot().selection).toEqual({activeCell: {row: 2, col: 2}, ranges: [range(2, 2)]});
  expect(session.snapshot().recentGoToTargets).toEqual(["C3"]);
  const before = session.snapshot();
  expect(special(session, "lastCell")).toEqual({ok: false, code: "noUsedCell"});
  expect(session.snapshot()).toBe(before);
});
it("excludes hidden rows, hidden columns and filtered rows within the used area", async () => {
  const session = setup();
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "Start"}, {row: 3, col: 3, input: "End"}]});
  await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}]});
  await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 2, hidden: true}]});
  expect((await session.execute({kind: "filter.set", target: {kind: "range", sheetId, filterId: "visibility"},
    range: range(0, 0, 3, 3), hasHeaders: true, criteria: {3: {type: "notEquals", value: "End"}}})).status).toBe("committed");
  expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toEqual({3: true});
  select(session, range(0, 0)); const before = session.snapshot();
  expect(special(session, "visibleCellsOnly")).toEqual({ok: true});
  expect(session.snapshot().selection).toEqual({activeCell: {row: 0, col: 0}, ranges: [
    range(0, 0, 0, 1), range(0, 3), range(2, 0, 2, 1), range(2, 3),
  ]});
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toBe(before.history);
  expect(session.snapshot().recentGoToTargets).toBe(before.recentGoToTargets);
});
it("selects coalesced validation coverage even when the sheet has no cell inputs", async () => {
  const session = setup();
  expect((await session.execute({kind: "dataValidation.create", sheetId, definition: {
    ranges: [range(1, 1, 2, 1), range(1, 2, 2, 2)], allowBlank: true, invalidBehavior: "reject",
    condition: {kind: "list", source: {kind: "literal", values: ["North", "South"]}},
  }})).status).toBe("committed");
  expect((await session.execute({kind: "dataValidation.create", sheetId, definition: {
    ranges: [range(1, 4, 2, 4)], allowBlank: true, invalidBehavior: "reject", condition: {kind: "boolean"},
  }})).status).toBe("committed");
  select(session, range(0, 0)); const before = session.snapshot();
  expect(special(session, "dataValidation")).toEqual({ok: true});
  expect(session.snapshot().selection).toEqual({activeCell: {row: 1, col: 1}, ranges: [range(1, 1, 2, 2), range(1, 4, 2, 4)]});
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toBe(before.history);
  expect(session.snapshot().recentGoToTargets).toBe(before.recentGoToTargets);
});
it("preserves the selected rectangle when no validation coverage exists", () => {
  const session = setup(); select(session, range(3, 2, 5, 4));
  const before = session.snapshot();
  expect(special(session, "dataValidation")).toEqual({ok: false, code: "noMatchingCells"});
  expect(session.snapshot()).toBe(before);
});
it("preserves the selection when a numeric cell has no matching errors", async () => {
  const session = setup(); await session.pasteText("10"); select(session, range(0, 0));
  const before = session.snapshot();
  expect(special(session, "errors")).toEqual({ok: false, code: "noMatchingCells"});
  expect(session.snapshot()).toBe(before);
});
