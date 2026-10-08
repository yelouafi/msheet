import {expect, it} from "vitest";
import {createWorkbookSession} from "@msheet/session/runtime";
import {createWorkbookGridFrame} from "../workbook-grid-frame";
import {hitTestWorkbookTableSelection} from "../workbook-table-selection";
const viewport = {width: 600, height: 300, scrollLeft: 0, scrollTop: 0};
it("resolves table edges through frozen panes and excludes ordinary cells and formula picking", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 3, col: 2}});
  await session.execute({kind: "sheet.setFreeze", sheetId: "sheet-1", rows: 1, cols: 1});
  const frame = createWorkbookGridFrame(session.snapshot(), {...viewport, scrollLeft: 50, scrollTop: 24});
  expect(hitTestWorkbookTableSelection(frame, {x: 162, y: 26})).toMatchObject({data: {start: {row: 1, col: 1}, end: {row: 3, col: 1}}, full: {start: {row: 0, col: 1}, end: {row: 3, col: 1}}});
  expect(hitTestWorkbookTableSelection(frame, {x: 52, y: 56})?.data).toEqual({start: {row: 2, col: 0}, end: {row: 2, col: 2}});
  expect(hitTestWorkbookTableSelection(frame, {x: 162, y: 56})).toBeNull();
  expect(hitTestWorkbookTableSelection(frame, {x: NaN, y: 26})).toBeNull();
  session.beginEdit("=");
  expect(hitTestWorkbookTableSelection(createWorkbookGridFrame(session.snapshot(), viewport), {x: 52, y: 26})).toBeNull();
  session.dispose();
});
it("uses the first visible body row when table headers are hidden", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 3, col: 2}});
  const tableId = Object.keys(session.snapshot().workbook.tables)[0];
  await session.execute({kind: "table.setStyle", tableId, options: {showHeaderRow: false}});
  const frame = createWorkbookGridFrame(session.snapshot(), viewport);
  expect(hitTestWorkbookTableSelection(frame, {x: 52, y: 26})).toBeNull();
  expect(hitTestWorkbookTableSelection(frame, {x: 52, y: 50})?.full).toEqual({start: {row: 1, col: 0}, end: {row: 3, col: 2}});
  session.dispose();
});
