import { expect, it } from "vitest";
import { createWorkbookSession } from "@msheet/session";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import { createWorkbookGridWindowInput } from "../workbook-grid-window";
import { buildGridRenderTransaction } from "../transaction";
const sheetId = "sheet-1";

it("builds zoomed layout and frozen panes from one captured replacement session version", async () => {
  const session = createWorkbookSession({rows: 5, cols: 4}, () => {});
  expect((await session.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.setDimensions", sheetId, axis: "row", writes: [{index: 2, size: 40}]},
    {kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 1, size: 150}]},
    {kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}]},
    {kind: "sheet.setAxisVisibility", sheetId, axis: "column", writes: [{index: 2, hidden: true}]},
    {kind: "outline.create", sheetId, axis: "row", start: 3, end: 3, collapsed: true},
    {kind: "sheet.setFreeze", sheetId, rows: 2, cols: 2},
  ]})).status).toBe("committed");
  const captured = session.snapshot(), input = createWorkbookGridWindowInput(captured, {zoom: 2});
  const width = DEFAULT_COL_WIDTH * 2, height = DEFAULT_ROW_HEIGHT * 2;
  expect(input.layout.columnBoundaries).toEqual([0, width, width + 300, width + 300, width * 2 + 300]);
  expect(input.layout.rowBoundaries).toEqual([0, height, height, height + 80, height + 80, height * 2 + 80]);
  expect(input.freeze).toEqual({frozenRows: 2, frozenColumns: 2, width: width + 300, height});
  const transaction = buildGridRenderTransaction({...input, viewport: {width: 900, height: 500, scrollLeft: 0, scrollTop: 0}});
  expect(transaction.freeze).toEqual(input.freeze);
  expect(transaction.cellPanes.length).toBe(4);
  await session.undo();
  expect(createWorkbookGridWindowInput(session.snapshot()).freeze).toMatchObject({width: 0, height: 0});
  expect(createWorkbookGridWindowInput(captured, {zoom: 2})).toEqual(input);
  session.dispose();
});

it("combines calculated filter visibility with authored hiding and follows the active sheet", async () => {
  const session = createWorkbookSession({rows: 4, cols: 3}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "2"}, {row: 2, col: 0, input: "8"},
  ]});
  await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 2, hidden: true}]});
  expect((await session.execute({kind: "filter.set", target: {kind: "range", sheetId, filterId: "amounts"},
    range: {start: {row: 0, col: 0}, end: {row: 2, col: 0}}, hasHeaders: true,
    criteria: {0: {type: "greaterThan", value: 5}}})).status).toBe("committed");
  const captured = session.snapshot(), height = DEFAULT_ROW_HEIGHT;
  expect(createWorkbookGridWindowInput(captured).layout.rowBoundaries).toEqual([0, height, height, height, height * 2]);
  await session.createSheet("Other");
  const current = createWorkbookGridWindowInput(session.snapshot());
  expect(current.activeSheetId).toBe(session.snapshot().activeSheetId);
  expect(current.activeSheetId).not.toBe(sheetId);
  expect(createWorkbookGridWindowInput(captured).activeSheetId).toBe(sheetId);
  for (const zoom of [0, -1, Infinity, NaN]) expect(() => createWorkbookGridWindowInput(captured, {zoom})).toThrow(RangeError);
  session.dispose();
});
