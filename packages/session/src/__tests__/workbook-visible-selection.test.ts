import { expect, it, vi } from "vitest";
import { createWorkbookSession } from "../workbook-session";
const sheetId = "sheet-1";
it("uses the used range for a single cell and preserves recents and history", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "a"}, {row: 2, col: 2, input: "b"}]});
  await session.execute({kind: "sheet.setAxisVisibility", sheetId, axis: "row", writes: [{index: 1, hidden: true}]});
  session.goTo("A1"); session.beginEdit("draft"); const before = session.snapshot(), listener = vi.fn(); session.subscribe(listener);
  expect(session.selectVisibleCells()).toEqual({ok: true});
  expect(session.snapshot().selection.ranges).toEqual([
    {start: {row: 0, col: 0}, end: {row: 0, col: 2}}, {start: {row: 2, col: 0}, end: {row: 2, col: 2}},
  ]);
  expect(listener).toHaveBeenCalledTimes(1); expect(session.snapshot().editing).toBeNull();
  expect(session.snapshot().recentGoToTargets).toBe(before.recentGoToTargets);
  expect(session.snapshot().history).toBe(before.history); expect(session.snapshot().workbook).toBe(before.workbook);
  const after = session.snapshot(); expect(session.selectVisibleCells()).toEqual({ok: true}); expect(session.snapshot()).toBe(after);
  session.dispose(); expect(() => session.selectVisibleCells()).toThrow("disposed");
});
it("keeps disjoint selections separate and retains drafts when all selected cells are hidden", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const ranges = [{start: {row: 1, col: 1}, end: {row: 2, col: 2}}, {start: {row: 4, col: 4}, end: {row: 5, col: 5}}];
  session.select(sheetId, {activeCell: ranges[0].start, ranges});
  expect(session.selectVisibleCells()).toEqual({ok: true}); expect(session.snapshot().selection.ranges).toEqual(ranges);
  await session.execute({kind: "outline.create", sheetId, axis: "row", start: 0, end: 9, collapsed: true});
  session.beginEdit("keep"); const before = session.snapshot();
  expect(session.selectVisibleCells()).toEqual({ok: false, code: "noMatchingCells"}); expect(session.snapshot()).toBe(before);
  session.dispose();
});
it("retains merge geometry and rejects output exhaustion before cancelling editing", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, mode: "all", coveredContent: "reject"});
  session.select(sheetId, {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 2, col: 2}}]});
  expect(session.selectVisibleCells()).toEqual({ok: true});
  expect(session.snapshot().selection).toEqual({activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 2, col: 2}}]});
  const limited = createWorkbookSession({rows: 10, cols: 10, calculationLimits: {maxMaterializedCells: 2}}, () => {});
  limited.beginEdit("keep"); const before = limited.snapshot();
  expect(limited.selectVisibleCells()).toEqual({ok: false, code: "calculationLimit"}); expect(limited.snapshot()).toBe(before);
  session.dispose(); limited.dispose();
});
