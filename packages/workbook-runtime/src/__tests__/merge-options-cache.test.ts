import {beforeEach, expect, it, vi} from "vitest";
import {createWorkbookRuntime} from "../index";
import {readWorkbookMergeOptions} from "../read-workbook-merge";
vi.mock("../read-workbook-merge", async importOriginal => {
  const original = await importOriginal<typeof import("../read-workbook-merge")>();
  return {...original, readWorkbookMergeOptions: vi.fn(original.readWorkbookMergeOptions)};
});
beforeEach(() => {vi.mocked(readWorkbookMergeOptions).mockClear();});
const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 0, col: 1}};
it("shares normalized inspections without sharing answers across workbook versions", async () => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 2}, () => {});
  try {
    const before = runtime.snapshot(), answer = before.mergeOptions(sheetId, range);
    expect(answer.modes.all.requiresDiscard).toBe(false);
    expect(before.mergeOptions(sheetId, {start: range.end, end: range.start})).toBe(answer);
    expect(readWorkbookMergeOptions).toHaveBeenCalledTimes(1);
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "preserve"}]})).status).toBe("committed");
    expect(runtime.snapshot().mergeOptions(sheetId, range).modes.all.requiresDiscard).toBe(true);
    expect(before.mergeOptions(sheetId, range)).toBe(answer);
    runtime.dispose();
    expect(before.mergeOptions(sheetId, range)).toBe(answer);
    expect(Object.isFrozen(answer.modes.all)).toBe(true);
    expect(() => before.mergeOptions("missing", range)).toThrow("does not exist");
    expect(() => before.mergeOptions(sheetId, {...range, sheet: sheetId})).toThrow("local");
    expect(() => before.mergeOptions(sheetId, {...range, end: {row: 100, col: 1}})).toThrow("inside");
    expect(readWorkbookMergeOptions).toHaveBeenCalledTimes(2);
  } finally {runtime.dispose();}
});
it("evicts old entries and retains the same budget-limited answer on repeated reads", () => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 2, calculationLimits: {maxMaterializedCells: 1}}, () => {});
  const snapshot = runtime.snapshot(); runtime.dispose();
  const first = snapshot.mergeOptions(sheetId, range);
  expect(first.modes.all).toMatchObject({status: "unavailable", code: "calculationLimit"});
  expect(snapshot.mergeOptions(sheetId, range)).toBe(first);
  for (let row = 1; row <= 64; row++) snapshot.mergeOptions(sheetId, {start: {row, col: 0}, end: {row, col: 1}});
  expect(readWorkbookMergeOptions).toHaveBeenCalledTimes(65);
  expect(snapshot.mergeOptions(sheetId, range)).toEqual(first);
  expect(readWorkbookMergeOptions).toHaveBeenCalledTimes(66);
});
