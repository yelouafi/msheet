import { expect, it } from "vitest";
import { createWorkbookRuntime } from "../index";
const range = {start: {row: 0, col: 0}, end: {row: 1, col: 1}};

it("reports covered content without mutation and shares command eligibility", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "covered"}]});
  const before = runtime.snapshot(), options = before.mergeOptions("sheet-1", range);
  expect(options.modes.all).toEqual({status: "available", requiresDiscard: true});
  expect(options.canUnmerge).toBe(false);
  expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute({kind: "cells.merge", sheetId: "sheet-1", range, mode: "all", coveredContent: "reject"})).status).toBe("rejected");
  expect((await runtime.execute({kind: "cells.merge", sheetId: "sheet-1", range, mode: "all", coveredContent: "discard"})).status).toBe("committed");
  expect(runtime.snapshot().mergeOptions("sheet-1", range)).toMatchObject({hasMerge: true, canUnmerge: true, modes: {all: {status: "unchanged"}, horizontal: {status: "unavailable"}, vertical: {status: "unavailable"}}});
  expect(before.mergeOptions("sheet-1", range)).toEqual(options);
});

it("checks table ownership independently for every mode and rejects qualified ranges", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "table.create", sheetId: "sheet-1", start: range.start, end: range.end});
  expect(Object.values(runtime.snapshot().mergeOptions("sheet-1", range).modes)).toHaveLength(3);
  expect(Object.values(runtime.snapshot().mergeOptions("sheet-1", range).modes).every(mode => mode.status === "unavailable")).toBe(true);
  expect(() => runtime.snapshot().mergeOptions("sheet-1", {...range, sheet: "other"})).toThrow("local");
  expect((await runtime.execute({kind: "cells.merge", sheetId: "sheet-1", range: {...range, sheet: "other"}, mode: "all", coveredContent: "discard"})).status).toBe("rejected");
});
