import {beforeEach, expect, it, vi} from "vitest";
import {createWorkbookRuntime} from "../index";
import {readCurrentRegion} from "../read-current-region";
vi.mock("../read-current-region", async importOriginal => {
  const original = await importOriginal<typeof import("../read-current-region")>();
  return {...original, readCurrentRegion: vi.fn(original.readCurrentRegion)};
});
beforeEach(() => {vi.mocked(readCurrentRegion).mockClear();});
const sheetId = "sheet-1", cell = {row: 0, col: 0};
it("shares queries while keeping captured versions isolated after edits and disposal", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 2}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{...cell, input: "header"}]});
  const before = runtime.snapshot(), initial = before.currentRegion(sheetId, cell);
  expect(before.currentRegion(sheetId, {...cell})).toBe(initial);
  expect(readCurrentRegion).toHaveBeenCalledTimes(1);
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "next"}]});
  expect(runtime.snapshot().currentRegion(sheetId, cell)).toEqual({start: cell, end: {row: 1, col: 0}});
  expect(readCurrentRegion).toHaveBeenCalledTimes(2);
  runtime.dispose();
  expect(before.currentRegion(sheetId, cell)).toBe(initial);
  expect(initial).toEqual({start: cell, end: cell});
  expect(Object.isFrozen(initial?.end)).toBe(true);
  expect(() => before.currentRegion(sheetId, {row: 10, col: 0})).toThrow("outside");
  expect(() => before.currentRegion("missing", cell)).toThrow("does not exist");
});
it("caches empty answers and bounds retained query entries", () => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 1}, () => {}), snapshot = runtime.snapshot();
  runtime.dispose();
  expect(snapshot.currentRegion(sheetId, cell)).toBeNull();
  expect(snapshot.currentRegion(sheetId, cell)).toBeNull();
  expect(readCurrentRegion).toHaveBeenCalledTimes(1);
  for (let row = 1; row <= 64; row++) expect(snapshot.currentRegion(sheetId, {row, col: 0})).toBeNull();
  expect(readCurrentRegion).toHaveBeenCalledTimes(65);
  expect(snapshot.currentRegion(sheetId, {row: 64, col: 0})).toBeNull();
  expect(readCurrentRegion).toHaveBeenCalledTimes(65);
  expect(snapshot.currentRegion(sheetId, cell)).toBeNull();
  expect(readCurrentRegion).toHaveBeenCalledTimes(66);
});
it("does not cache budget failures or bypass limits on area-limited queries", async () => {
  const limited = createWorkbookRuntime({rows: 10, cols: 2, calculationLimits: {maxCellReads: 1}}, () => {});
  const snapshot = limited.snapshot(); limited.dispose();
  for (let attempt = 0; attempt < 2; attempt++) expect(() => snapshot.currentRegion(sheetId, cell)).toThrow("maxCellReads");
  expect(readCurrentRegion).toHaveBeenCalledTimes(2);
  const runtime = createWorkbookRuntime({rows: 10, cols: 2}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{...cell, input: "a"}, {row: 1, col: 0, input: "b"}]});
  const captured = runtime.snapshot(); runtime.dispose();
  expect(captured.currentRegion(sheetId, cell)?.end.row).toBe(1);
  expect(captured.currentRegionWithinCellLimit(sheetId, cell, 1)).toMatchObject({range: null, exceededCellLimit: true});
});
