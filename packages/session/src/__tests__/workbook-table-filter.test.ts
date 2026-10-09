import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS} from "@msheet/core/protection";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookTableFilterHeadersReadModel} from "../workbook-table-filter";

async function setup() {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 1, col: 0, input: "x"}, {row: 1, col: 1, input: "2"},
    {row: 2, col: 0, input: "y"}, {row: 2, col: 1, input: "1"},
    {row: 3, col: 0, input: "x"}, {row: 3, col: 1, input: "3"},
  ]});
  await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 3, col: 1}});
  return {session, sheetId, headers: getWorkbookTableFilterHeadersReadModel(session.snapshot())};
}

it("merges queued column criteria and clears only the captured column, with exact undo", async () => {
  const {session, sheetId, headers} = await setup(), [a, b] = headers;
  const before = session.snapshot();
  const first = session.execute({...a.clearCommand, criterion: {type: "equals", value: "x"}});
  const second = session.execute({...b.clearCommand, criterion: {type: "greaterThan", value: 2}});
  expect((await first).status).toBe("committed"); expect((await second).status).toBe("committed");
  expect(session.snapshot().workbook.tables[a.tableId].filter?.criteria).toEqual({0: {type: "equals", value: "x"}, 1: {type: "greaterThan", value: 2}});
  expect(session.snapshot().workbook.sheet(sheetId).filteredRows).toMatchObject({1: true, 2: true});
  const filtered = session.snapshot().workbook.document();
  await session.execute(a.clearCommand);
  expect(session.snapshot().workbook.tables[a.tableId].filter?.criteria).toEqual({1: {type: "greaterThan", value: 2}});
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(filtered);
  expect(getWorkbookTableFilterHeadersReadModel(before)).toEqual(headers); session.dispose();
});

it("resolves sorting and filtering column IDs after an earlier queued insertion", async () => {
  const {session, sheetId, headers} = await setup(), b = headers[1];
  const insert = session.execute({kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "insert", index: 0, count: 1});
  const sort = session.execute(b.sortOptions[0].command);
  expect((await insert).status).toBe("committed"); expect((await sort).status).toBe("committed");
  expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 1})?.value).toBe("y");
  await session.execute({...b.clearCommand, criterion: {type: "equals", value: 1}});
  expect(session.snapshot().workbook.tables[b.tableId].filter?.criteria).toEqual({2: {type: "equals", value: 1}});
  expect(getWorkbookTableFilterHeadersReadModel(session.snapshot())[1].cell.col).toBe(2);
  await session.execute({kind: "table.delete", tableIds: [b.tableId]});
  const before = session.snapshot();
  expect(await session.execute(b.clearCommand)).toMatchObject({status: "rejected", code: "missingTableColumn"});
  expect(session.snapshot()).toBe(before); session.dispose();
});

it("exposes header visibility, filter state and protection/editing availability without mutations", async () => {
  const {session, sheetId, headers} = await setup(), a = headers[0];
  expect(a.enabled).toBe(true);
  session.beginEdit("draft");
  expect(getWorkbookTableFilterHeadersReadModel(session.snapshot())).toHaveLength(2);
  expect(getWorkbookTableFilterHeadersReadModel(session.snapshot()).every(header => !header.enabled)).toBe(true);
  session.cancelEdit();
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}});
  expect(getWorkbookTableFilterHeadersReadModel(session.snapshot())).toHaveLength(2);
  expect(getWorkbookTableFilterHeadersReadModel(session.snapshot()).every(header => !header.enabled)).toBe(true);
  expect((await session.execute({...a.clearCommand, criterion: {type: "blank"}})).status).toBe("rejected");
  await session.undo();
  await session.execute({kind: "table.setStyle", tableId: a.tableId, options: {showFilterButtons: false}});
  expect(getWorkbookTableFilterHeadersReadModel(session.snapshot())).toEqual([]); session.dispose();
});

it("owns nested criterion input and rejects malformed criteria without publishing", async () => {
  const {session, headers} = await setup(), a = headers[0];
  const criterion = {type: "oneOf" as const, values: ["x"]};
  const applying = session.execute({...a.clearCommand, criterion});
  criterion.values.push("y");
  expect((await applying).status).toBe("committed");
  expect(session.snapshot().workbook.tables[a.tableId].filter?.criteria[0]).toMatchObject({type: "oneOf", values: ["x"]});
  const before = session.snapshot();
  const invalid = {...a.clearCommand, criterion: {type: "oneOf", values: 5}};
  expect((await session.execute(invalid as never)).status).toBe("rejected");
  expect(session.snapshot()).toBe(before); session.dispose();
});

it("resolves multiple sort column identities after a queued insertion and undoes exactly", async () => {
  const {session, sheetId, headers: [a, b]} = await setup();
  const insert = session.execute({kind: "sheet.spliceAxis", sheetId, axis: "column", operation: "insert", index: 0, count: 1});
  const sort = session.execute({kind: "session.sortTableColumns", tableId: a.tableId, keys: [{columnId: a.columnId, order: "asc"}, {columnId: b.columnId, order: "desc"}]});
  await insert; const before = session.snapshot().workbook.document();
  expect((await sort).status).toBe("committed");
  expect([1, 2, 3].map(row => session.snapshot().workbook.cell(sheetId, {row, col: 2})?.input)).toEqual(["3", "2", "1"]);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  for (const keys of [[], [{columnId: "missing", order: "asc"}], [{columnId: a.columnId, order: "asc"}, {columnId: a.columnId, order: "desc"}], [null]]) {
    const snapshot = session.snapshot();
    expect((await session.execute({kind: "session.sortTableColumns", tableId: a.tableId, keys} as never)).status).toBe("rejected");
    expect(session.snapshot()).toBe(snapshot);
  }
  session.dispose();
});
