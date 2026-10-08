import { expect, it, vi } from "vitest";
import { createWorkbookSession } from "../workbook-session";
const sheetId = "sheet-1";

it("selects regions and the last formatted cell with one publication and no workbook history change", async () => {
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "a"}, {row: 1, col: 0, input: "b"}]});
  await session.execute({kind: "cells.format", sheetId, writes: [{row: 8, col: 9, format: {bold: true}}]});
  session.beginEdit("draft"); const before = session.snapshot(), listener = vi.fn(); session.subscribe(listener);
  expect(session.selectCurrentRegion()).toEqual({ok: true, sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}});
  expect(listener).toHaveBeenCalledTimes(1); expect(session.snapshot().editing).toBeNull();
  expect(session.goToLastCell()).toMatchObject({ok: true, range: {start: {row: 8, col: 9}, end: {row: 8, col: 9}}});
  expect(listener).toHaveBeenCalledTimes(2);
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toBe(before.history);
  expect(session.snapshot().recentGoToTargets).toEqual(["J9", "A1:A2"]);
  session.dispose(); expect(() => session.goToLastCell()).toThrow("disposed"); expect(() => session.selectCurrentRegion()).toThrow("disposed");
});

it("keeps failed navigation and its draft unchanged and selects an isolated blank cell", () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  session.beginEdit("keep"); const before = session.snapshot();
  expect(session.goToLastCell()).toEqual({ok: false, code: "noUsedCell"}); expect(session.snapshot()).toBe(before);
  expect(session.selectCurrentRegion()).toEqual({ok: true, sheetId, range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}});
  expect(session.snapshot().editing).toBeNull();
  const limited = createWorkbookSession({rows: 10, cols: 10, calculationLimits: {maxCellReads: 1}}, () => {});
  limited.beginEdit("keep"); const limitedBefore = limited.snapshot();
  expect(limited.selectCurrentRegion()).toEqual({ok: false, code: "calculationLimit"}); expect(limited.snapshot()).toBe(limitedBefore);
  session.dispose(); limited.dispose();
});
