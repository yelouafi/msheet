import { expect, it } from "vitest";
import { createWorkbookSession } from "@msheet/session";
import { DEFAULT_COL_WIDTH, DEFAULT_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import { createWorkbookGridWindowInput } from "../workbook-grid-window";
import { buildGridRenderTransaction } from "../transaction";
const sheetId = "sheet-1";

it("owns window defaults and forwards explicit viewport options without replacing sheet dimensions", () => {
  const session = createWorkbookSession({rows: 5, cols: 7}, () => {});
  const snapshot = session.snapshot();
  const defaults = createWorkbookGridWindowInput(snapshot);
  expect(defaults).toMatchObject({activeSheetId: sheetId, rows: 5, cols: 7,
    chrome: {rowHeaderWidth: 50, columnHeaderHeight: 24}, overscan: {x: 240, y: 96}});
  const chrome = {rowHeaderWidth: 60, columnHeaderHeight: 30};
  const overscan = {x: 120, y: 48};
  const splitPane = {preference: {horizontalRatio: 0.5, verticalRatio: 0.5}};
  const onViewportChange = () => {};
  const input = createWorkbookGridWindowInput(snapshot, {chrome, overscan, splitPane, splitPaneSheetId: sheetId, onViewportChange});
  expect(input).toMatchObject({activeSheetId: sheetId, rows: 5, cols: 7, chrome, overscan, splitPane, splitPaneSheetId: sheetId});
  expect(input.onViewportChange).toBe(onViewportChange);
  expect(input.layout).toBe(defaults.layout);
  session.dispose();
});

it("refreshes exact layout boundaries after dimension changes while preserving captured geometry", async () => {
  const session = createWorkbookSession({rows: 3, cols: 3}, () => {});
  await session.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 1, size: 150}]},
    {kind: "sheet.setDimensions", sheetId, axis: "row", writes: [{index: 2, size: 40}]},
  ]});
  const captured = session.snapshot();
  const first = createWorkbookGridWindowInput(captured).layout;
  expect(first.columnBoundaries).toEqual([0, 100, 250, 350]);
  expect(first.rowBoundaries).toEqual([0, 24, 48, 88]);
  expect(createWorkbookGridWindowInput(captured).layout).toBe(first);
  expect((await session.execute({kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 1, size: 180}]})).status).toBe("committed");
  expect(createWorkbookGridWindowInput(session.snapshot()).layout.columnBoundaries).toEqual([0, 100, 280, 380]);
  expect(createWorkbookGridWindowInput(captured).layout).toBe(first);
  expect(first.columnBoundaries).toEqual([0, 100, 250, 350]);
  session.dispose();
});

it("scales exact session dimensions and restores unzoomed geometry", async () => {
  const session = createWorkbookSession({rows: 2, cols: 2}, () => {});
  await session.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.setDimensions", sheetId, axis: "column", writes: [{index: 1, size: 150}]},
    {kind: "sheet.setDimensions", sheetId, axis: "row", writes: [{index: 1, size: 40}]},
  ]});
  await session.execute({kind: "sheet.setZoom", sheetId, zoom: 150});
  const captured = session.snapshot();
  const zoomed = createWorkbookGridWindowInput(captured).layout;
  expect(zoomed.columnBoundaries).toEqual([0, 150, 375]);
  expect(zoomed.rowBoundaries).toEqual([0, 36, 96]);
  await session.execute({kind: "sheet.setZoom", sheetId, zoom: 100});
  const reset = createWorkbookGridWindowInput(session.snapshot()).layout;
  expect(reset.columnBoundaries).toEqual([0, 100, 250]);
  expect(reset.rowBoundaries).toEqual([0, 24, 64]);
  expect(zoomed.columnBoundaries).toEqual([0, 150, 375]);
  session.dispose();
});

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
  await session.execute({kind: "sheet.setZoom", sheetId, zoom: 200});
  const captured = session.snapshot(), input = createWorkbookGridWindowInput(captured);
  const width = DEFAULT_COL_WIDTH * 2, height = DEFAULT_ROW_HEIGHT * 2;
  expect(input.layout.columnBoundaries).toEqual([0, width, width + 300, width + 300, width * 2 + 300]);
  expect(input.layout.rowBoundaries).toEqual([0, height, height, height + 80, height + 80, height * 2 + 80]);
  expect(input.freeze).toEqual({frozenRows: 2, frozenColumns: 2, width: width + 300, height});
  const transaction = buildGridRenderTransaction({...input, viewport: {width: 900, height: 500, scrollLeft: 0, scrollTop: 0}});
  expect(transaction.freeze).toEqual(input.freeze);
  expect(transaction.cellPanes.length).toBe(4);
  await session.undo();
  expect(createWorkbookGridWindowInput(session.snapshot()).freeze).toMatchObject({width: 0, height: 0});
  expect(createWorkbookGridWindowInput(captured)).toEqual(input);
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
  expect(createWorkbookGridWindowInput(captured).layout.rowBoundaries).toEqual([0, height, height, height * 2, height * 3]);
  expect((await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 2, hidden: true}]})).status).toBe("committed");
  expect(session.snapshot().workbook.sheet(sheetId)).toMatchObject({hiddenRows: {2: true}, filteredRows: {1: true}});
  expect(createWorkbookGridWindowInput(session.snapshot()).layout.rowBoundaries).toEqual([0, height, height, height, height * 2]);
  await session.createSheet("Other");
  const current = createWorkbookGridWindowInput(session.snapshot());
  expect(current.activeSheetId).toBe(session.snapshot().activeSheetId);
  expect(current.activeSheetId).not.toBe(sheetId);
  expect(createWorkbookGridWindowInput(captured).activeSheetId).toBe(sheetId);
  session.dispose();
});
