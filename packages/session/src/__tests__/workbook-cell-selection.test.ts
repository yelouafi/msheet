import { expect, it } from "vitest";
import { createWorkbookSession } from "../workbook-session";
const sheetId = "sheet-1";
it("selects merged anchors and expands shift ranges around merged cells", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 1, col: 1}, end: {row: 2, col: 2}}, mode: "all", coveredContent: "reject"});
  await session.selectCell(sheetId, {row: 2, col: 2});
  expect(session.snapshot().selection).toEqual({activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 2, col: 2}}]});
  await session.selectCell(sheetId, {row: 0, col: 0}, true);
  expect(session.snapshot().selection).toEqual({activeCell: {row: 1, col: 1}, ranges: [{start: {row: 2, col: 2}, end: {row: 0, col: 0}}]});
  session.dispose();
});
it("validates pointer targets before committing and selects after one accepted edit", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  session.beginEdit("hello");
  const before = session.snapshot();
  await expect(session.selectCell(sheetId, {row: 999, col: 0})).rejects.toThrow();
  expect(session.snapshot()).toBe(before);
  expect((await session.selectCell(sheetId, {row: 2, col: 3}))?.status).toBe("committed");
  expect(session.snapshot().editing).toBeNull();
  expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 3});
  expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.value).toBe("hello");
  expect(session.snapshot().history.undoDepth).toBe(1);
  await session.undo();
  expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 0});
  session.dispose();
});

it("publishes navigation focus with extended selections and preserves old reads", () => {
  const session = createWorkbookSession({rows: 100, cols: 20}, () => {});
  const observed: unknown[] = []; session.subscribe(snapshot => {observed.push(snapshot.selectionFocus);});
  const before = session.snapshot();
  session.navigate("down", true);
  const extended = session.snapshot();
  expect(extended.selection.activeCell).toEqual({row: 0, col: 0});
  expect(extended.selectionFocus).toEqual({row: 1, col: 0});
  expect(observed).toEqual([{row: 1, col: 0}]);
  session.navigate("down", true);
  expect(session.snapshot().selectionFocus).toEqual({row: 2, col: 0});
  expect(before.selectionFocus).toEqual({row: 0, col: 0});
  expect(extended.selectionFocus).toEqual({row: 1, col: 0});
  expect(Object.isFrozen(extended.selectionFocus)).toBe(true);
  session.dispose();
});

it("selects full headers, extends their axes and commits a draft before selecting", async () => {
  const session = createWorkbookSession({rows: 10, cols: 8}, () => {});
  await session.selectHeader(sheetId, {kind: "row", index: 2});
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 2, col: 0}, end: {row: 2, col: 7}}]);
  await session.selectHeader(sheetId, {kind: "row", index: 4}, true);
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 2, col: 0}, end: {row: 4, col: 7}}]);
  expect(session.snapshot().selectionFocus).toEqual({row: 4, col: 0, axis: "row"});
  session.beginEdit("draft");
  const before = session.snapshot(); await expect(session.selectHeader(sheetId, {kind: "column", index: 999})).rejects.toThrow();
  expect(session.snapshot()).toBe(before);
  expect((await session.selectHeader(sheetId, {kind: "column", index: 3}))?.status).toBe("committed");
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 3}, end: {row: 9, col: 3}}]);
  expect(session.snapshot().selectionFocus).toEqual({row: 0, col: 3, axis: "column"});
  await session.selectHeader(sheetId, {kind: "all"});
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 9, col: 7}}]);
  expect(session.snapshot().history.undoDepth).toBe(1); session.dispose();
});
it("expands header selection across intersecting merged cells", async () => {
  const session = createWorkbookSession({rows: 10, cols: 8}, () => {});
  await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 1, col: 1}, end: {row: 3, col: 2}}, mode: "all", coveredContent: "reject"});
  await session.selectHeader(sheetId, {kind: "row", index: 2});
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 1, col: 0}, end: {row: 3, col: 7}}]);
  session.dispose();
});
