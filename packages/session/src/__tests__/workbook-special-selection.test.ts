import { expect, it, vi } from "vitest";
import { createWorkbookSession } from "../workbook-session";
const sheetId = "sheet-1";
it("selects matching values within exact disjoint areas and cancels editing once", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "1"}, {row: 1, col: 1, input: "2"}, {row: 2, col: 2, input: "3"}, {row: 3, col: 3, input: "4"},
  ]});
  const ranges = [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}, {start: {row: 3, col: 3}, end: {row: 4, col: 4}}];
  session.select(sheetId, {activeCell: ranges[0].start, ranges}); session.beginEdit("draft");
  const before = session.snapshot(), listener = vi.fn(); session.subscribe(listener);
  expect(session.selectCellsByKind("constants", {valueTypes: ["numbers"]})).toEqual({ok: true});
  expect(session.snapshot().selection.ranges).toEqual([0, 1, 3].map(index => ({start: {row: index, col: index}, end: {row: index, col: index}})));
  expect(session.snapshot().editing).toBeNull(); expect(listener).toHaveBeenCalledTimes(1);
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toBe(before.history);
  expect(session.snapshot().recentGoToTargets).toBe(before.recentGoToTargets);
  session.dispose(); expect(() => session.selectCellsByKind("blanks")).toThrow("disposed");
});
it("searches the used area from one cell and preserves drafts on missing matches or limits", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 4, col: 4, input: "42"}]});
  expect(session.selectCellsByKind("constants")).toEqual({ok: true});
  expect(session.snapshot().selection.activeCell).toEqual({row: 4, col: 4});
  session.beginEdit("keep"); const before = session.snapshot();
  expect(session.selectCellsByKind("errors")).toEqual({ok: false, code: "noMatchingCells"}); expect(session.snapshot()).toBe(before);
  const limited = createWorkbookSession({rows: 10, cols: 10, calculationLimits: {maxMaterializedCells: 1}}, () => {});
  limited.beginEdit("keep"); const limitedBefore = limited.snapshot();
  expect(limited.selectCellsByKind("blanks")).toEqual({ok: false, code: "calculationLimit"}); expect(limited.snapshot()).toBe(limitedBefore);
  session.dispose(); limited.dispose();
});
