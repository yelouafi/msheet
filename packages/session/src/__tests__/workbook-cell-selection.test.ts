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
  expect(session.snapshot().selection.ranges).toEqual([{whole: "rows" as const, start: {row: 2, col: 0}, end: {row: 2, col: 7}}]);
  await session.selectHeader(sheetId, {kind: "row", index: 4}, true);
  expect(session.snapshot().selection.ranges).toEqual([{whole: "rows" as const, start: {row: 2, col: 0}, end: {row: 4, col: 7}}]);
  expect(session.snapshot().selectionFocus).toEqual({row: 4, col: 0, axis: "row"});
  session.beginEdit("draft");
  const before = session.snapshot(); await expect(session.selectHeader(sheetId, {kind: "column", index: 999})).rejects.toThrow();
  expect(session.snapshot()).toBe(before);
  expect((await session.selectHeader(sheetId, {kind: "column", index: 3}))?.status).toBe("committed");
  expect(session.snapshot().selection.ranges).toEqual([{whole: "columns" as const, start: {row: 0, col: 3}, end: {row: 9, col: 3}}]);
  expect(session.snapshot().selectionFocus).toEqual({row: 0, col: 3, axis: "column"});
  await session.selectHeader(sheetId, {kind: "all"});
  expect(session.snapshot().selection.ranges).toEqual([{whole: "sheet" as const, start: {row: 0, col: 0}, end: {row: 9, col: 7}}]);
  expect(session.snapshot().history.undoDepth).toBe(1); session.dispose();
});
it("expands header selection across intersecting merged cells", async () => {
  const session = createWorkbookSession({rows: 10, cols: 8}, () => {});
  await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 1, col: 1}, end: {row: 3, col: 2}}, mode: "all", coveredContent: "reject"});
  await session.selectHeader(sheetId, {kind: "row", index: 2});
  expect(session.snapshot().selection.ranges).toEqual([{whole: "rows" as const, start: {row: 1, col: 0}, end: {row: 3, col: 7}}]);
  session.dispose();
});

it("retains no-op selection identity when a later overlay publication occurs", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.selectCell(sheetId, {row: 0, col: 1});
  const before = session.snapshot(), selection = before.selection;
  await session.selectCell(sheetId, {row: 0, col: 1}, true);
  expect(session.snapshot()).toBe(before);
  session.setConditionalFormatReference({sheetId, cell: {row: 0, col: 1}, target: "formulaInput", input: "=B1"});
  expect(session.snapshot().selection).toBe(selection);
  expect(session.snapshot().selectionFocus).toEqual({row: 0, col: 1});
  session.dispose();
});

it("adds merged cell ranges and extends only the last range without workbook history", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 2, col: 2}, end: {row: 3, col: 3}}, mode: "all", coveredContent: "reject"});
  const before = session.snapshot();
  await session.selectCell(sheetId, {row: 3, col: 3}, false, true);
  expect(session.snapshot().selection).toEqual({activeCell: {row: 2, col: 2}, ranges: [
    {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, {start: {row: 2, col: 2}, end: {row: 3, col: 3}}]});
  await session.selectCell(sheetId, {row: 4, col: 4}, true);
  expect(session.snapshot().selection.ranges).toEqual([
    {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, {start: {row: 2, col: 2}, end: {row: 4, col: 4}}]);
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toBe(before.history);
  await session.createSheet("Other");
  await session.selectCell(sheetId, {row: 7, col: 7}, false, true);
  expect(session.snapshot().selection.ranges).toEqual([{start: {row: 7, col: 7}, end: {row: 7, col: 7}}]);
  session.dispose();
});

it("adds and extends whole-axis ranges and replaces them from the corner", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.selectHeader(sheetId, {kind: "column", index: 1});
  await session.selectHeader(sheetId, {kind: "column", index: 3}, false, true);
  await session.selectHeader(sheetId, {kind: "column", index: 4}, true);
  expect(session.snapshot().selection).toEqual({activeCell: {row: 0, col: 3}, ranges: [
    {whole: "columns" as const, start: {row: 0, col: 1}, end: {row: 9, col: 1}}, {whole: "columns" as const, start: {row: 0, col: 3}, end: {row: 9, col: 4}}]});
  await session.selectHeader(sheetId, {kind: "row", index: 6}, false, true);
  await session.selectHeader(sheetId, {kind: "row", index: 5}, true);
  expect(session.snapshot().selection.ranges).toHaveLength(3);
  expect(session.snapshot().selection.ranges[2]).toEqual({whole: "rows" as const, start: {row: 6, col: 0}, end: {row: 5, col: 9}});
  await session.selectHeader(sheetId, {kind: "all"}, true, true);
  expect(session.snapshot().selection.ranges).toEqual([{whole: "sheet" as const, start: {row: 0, col: 0}, end: {row: 9, col: 9}}]);
  session.dispose();
});
