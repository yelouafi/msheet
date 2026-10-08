import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
import { expect, it } from "vitest";
import { createWorkbookSession } from "../workbook-session";
const sheetId = "sheet-1";
async function fixture(totals = false) {
  const session = createWorkbookSession({ rows: 12, cols: 10 }, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "A"}, {row: 0, col: 1, input: "B"}, {row: 5, col: 4, input: "below"}, {row: 0, col: 5, input: "=E6"}]});
  await session.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  if (totals) await session.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true});
  session.goTo("B3"); await session.clearHistory();
  return session;
}
for (const totals of [false, true]) it(`inserts a row at the table tail with totals=${totals} in one publication/history step`, async () => {
  const session = await fixture(totals), before = session.snapshot(), seen: number[] = [];
  session.subscribe(snapshot => seen.push(snapshot.selection.activeCell.row));
  const outcome = await session.tab();
  expect(outcome?.status).toBe("committed");
  expect(seen).toEqual([3]);
  expect(session.snapshot().selection.activeCell).toEqual({row: 3, col: 0});
  expect(session.snapshot().workbook.tables["table-1"].range.end.row).toBe(totals ? 4 : 3);
  expect(session.snapshot().workbook.cell(sheetId, {row: 6, col: 4})?.input).toBe("below");
  expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 5})?.input).toBe("=E7");
  expect(session.snapshot().history.undoDepth).toBe(1);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(session.snapshot().selection).toEqual(before.selection);
  await session.redo(); expect(session.snapshot().selection.activeCell).toEqual({row: 3, col: 0});
  session.dispose();
});
it("wraps through visible table rows and columns in both directions", async () => {
  const session = await fixture(); session.goTo("B2");
  await session.tab(); expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 0});
  await session.tab(true); expect(session.snapshot().selection.activeCell).toEqual({row: 1, col: 1});
  await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 1, hidden: true}]});
  session.goTo("A2"); await session.tab(); expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 0});
  session.dispose();
});
it("preserves newer navigation and rejects a stale queued insertion", async () => {
  const session = await fixture();
  const first = session.tab(), second = session.tab(); session.goTo("H8");
  expect((await first)?.status).toBe("committed"); expect((await second)?.status).toBe("rejected");
  // Structural insertion rebases the newer selection, rather than stealing it.
  expect(session.snapshot().selection.activeCell).toEqual({row: 8, col: 7});
  expect(session.snapshot().history.undoDepth).toBe(1);
  session.dispose();
});
it("uses horizontal navigation outside a single table body cell and ignores active editing", async () => {
  const session = await fixture(); session.goTo("D5:E6");
  const before = session.snapshot().history;
  await session.tab(); expect(session.snapshot().selection.activeCell).toEqual({row: 4, col: 4});
  await session.tab(true); expect(session.snapshot().selection.activeCell).toEqual({row: 4, col: 3});
  expect(session.snapshot().history).toBe(before);
  session.beginEdit("draft"); const editing = session.snapshot(); await session.tab(); expect(session.snapshot()).toBe(editing);
  session.dispose();
});

it("commits a last-cell edit and table row insertion together with exact undo", async () => {
  const session = await fixture(true), before = session.snapshot();
  session.beginEdit("42"); const observed: string[] = [];
  session.subscribe(snapshot => { if (!snapshot.editing) observed.push(`${snapshot.workbook.cell(sheetId, {row: 2, col: 1})?.input}:${snapshot.selection.activeCell.row}`); });
  expect((await session.commitEditAndTab())?.status).toBe("committed");
  expect(observed).toEqual(["42:3"]);
  expect(session.snapshot().history.undoDepth).toBe(1);
  expect(session.snapshot().workbook.tables["table-1"].range.end.row).toBe(4);
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect(session.snapshot().selection).toEqual(before.selection);
  session.dispose();
});
it("shifts an adjacent table instead of absorbing its cells", async () => {
  const session = await fixture();
  await session.execute({kind: "table.create", sheetId, name: "Below", start: {row: 3, col: 0}, end: {row: 4, col: 1}});
  // Structural insertion safely shifts a neighboring table, rather than absorbing it.
  session.beginEdit("42");
  const outcome = await session.commitEditAndTab();
  expect(outcome, JSON.stringify(outcome)).toMatchObject({status: "committed"});
  expect(session.snapshot().workbook.tables["table-2"].range.start.row).toBe(4);
  session.dispose();
});
it("rejects protected table growth without committing the submitted edit", async () => {
  const session = await fixture();
  await session.execute({kind: "cells.format", sheetId, writes: [{row: 2, col: 1, format: {locked: false}}]});
  await session.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS, insertRows: true}}});
  const before = session.snapshot(); session.beginEdit("42");
  expect((await session.commitEditAndTab())?.status).toBe("rejected");
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().selection).toEqual(before.selection);
  expect(session.snapshot().history).toBe(before.history);
  expect(session.snapshot().editing?.input).toBe("42");
  expect(session.snapshot().editing?.status).toBe("editing");
  session.dispose();
});
