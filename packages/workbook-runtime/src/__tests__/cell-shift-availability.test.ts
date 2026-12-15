import {expect, it, vi} from "vitest";
import {createWorkbookRuntime} from "../index";
import {WorkbookRuntime} from "../WorkbookRuntime";
import {CellShiftAvailability, type WorkbookCellShiftQuery} from "../cell-shift-availability";
import * as background from "../prepare-authored-command-background";
import {DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as permissions} from "@msheet/core/protection";
const sheetId = "sheet-1";
const query = (row = 10): WorkbookCellShiftQuery => ({sheetId, axis: "column", operation: "delete", range: {start: {row, col: 2}, end: {row, col: 2}}});

it("shares repeated checks and invalidates them after a publication without publishing its own candidate", async () => {
  const runtime = createWorkbookRuntime({rows: 500, cols: 12}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: Array.from({length: 400}, (_, row) => ({row, col: 0, input: `=${row}+1`}))})).status).toBe("committed");
    const before = runtime.snapshot(), listener = vi.fn(), unsubscribe = runtime.subscribe(listener);
    const prepare = vi.spyOn(background, "prepareAuthoredCommandBackground");
    try {
      const {checkCellShift} = runtime;
      const first = checkCellShift(query()), second = checkCellShift(query());
      expect(first).toBe(second);
      expect(prepare).not.toHaveBeenCalled();
      expect(await first).toEqual({status: "available", revision: before.revision});
      expect(prepare).toHaveBeenCalledTimes(1);
      expect(runtime.checkCellShift(query())).toBe(first);
      expect(runtime.snapshot()).toBe(before);
      expect(listener).not.toHaveBeenCalled();
      expect(runtime.pendingCommandCount()).toBe(0);
      expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 499, col: 11, input: "publish"}]})).status).toBe("committed");
      const after = runtime.snapshot(), fresh = runtime.checkCellShift(query());
      expect(fresh).not.toBe(first);
      expect(await fresh).toEqual({status: "available", revision: after.revision});
      expect(prepare).toHaveBeenCalledTimes(2);
      expect(runtime.snapshot()).toBe(after);
      expect(listener).toHaveBeenCalledTimes(1);
    } finally {prepare.mockRestore(); unsubscribe();}
  } finally {runtime.dispose();}
});

it("fails closed on allocation failure without caching the failure or publishing", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 8}, () => {}), before = runtime.snapshot(), listener = vi.fn();
  const input: WorkbookCellShiftQuery = {sheetId, axis: "column", operation: "delete",
    range: {start: {row: 1, col: 1}, end: {row: 1, col: 1}}};
  const unsubscribe = runtime.subscribe(listener), prepare = vi.spyOn(background, "prepareAuthoredCommandBackground");
  try {
    prepare.mockImplementationOnce(() => {throw new RangeError("allocation failed");});
    expect(await runtime.checkCellShift(input)).toEqual({status: "unavailable", revision: before.revision,
      code: "cellShiftPlanningFailed", message: "allocation failed"});
    expect(await runtime.checkCellShift(input)).toEqual({status: "available", revision: before.revision});
    expect(prepare).toHaveBeenCalledTimes(2);
    expect(runtime.snapshot()).toBe(before); expect(listener).not.toHaveBeenCalled();
  } finally {prepare.mockRestore(); unsubscribe(); runtime.dispose();}
});

it("owns query inputs and uses real protection semantics without returning a prepared candidate", async () => {
  const runtime = createWorkbookRuntime({rows: 8, cols: 8}, () => {});
  try {
    const input = query(1), pending = runtime.checkCellShift(input);
    input.range.end.row = 1000;
    expect(await pending).toEqual({status: "available", revision: 0});
    expect(runtime.checkCellShift(query(1))).toBe(pending);
    expect(await runtime.checkCellShift(input)).toMatchObject({status: "unavailable"});
    expect((await runtime.execute({kind: "sheet.protect", sheetId, definition: {permissions: {...permissions}}})).status).toBe("committed");
    const checked = await runtime.checkCellShift({...query(1), operation: "delete"});
    expect(checked).toMatchObject({status: "unavailable", code: "worksheetProtected"});
    expect(Object.keys(checked).sort()).toEqual(["code", "message", "revision", "status"]);
    const getter = vi.fn();
    const hostile = Object.defineProperty({}, "sheetId", {get: getter}) as WorkbookCellShiftQuery;
    expect(await runtime.checkCellShift(hostile)).toMatchObject({status: "unavailable", code: "invalidCellShift"});
    expect(getter).not.toHaveBeenCalled();
  } finally {runtime.dispose();}
});

it("cancels stale suspended queries and bounds outstanding work and cached results", async () => {
  const seed = new WorkbookRuntime({rows: 100, cols: 8}, () => {});
  let current = seed.read();
  let resolve!: (result: {status: "unchanged"}) => void;
  const result = new Promise<{status: "unchanged"}>(done => {resolve = done;}), cancel = vi.fn();
  const prepare = vi.fn(() => ({status: "pending" as const, result, cancel}));
  const availability = new CellShiftAvailability(() => current, prepare);
  try {
    const first = availability.check(query(1)); await Promise.resolve();
    expect(prepare).toHaveBeenCalledTimes(1);
    current = {...current, revision: current.revision + 1}; availability.invalidate();
    expect(await first).toEqual({status: "stale", revision: 0});
    expect(cancel).toHaveBeenCalledTimes(1);
    const queued = Array.from({length: 33}, (_, row) => availability.check(query(row)));
    expect(await queued[0]).toEqual({status: "canceled", revision: 1});
    await Promise.resolve();
    expect(prepare).toHaveBeenCalledTimes(33);
    availability.dispose();
    expect((await Promise.all(queued))).toHaveLength(33);
    expect((await Promise.all(queued)).every(value => value.status === "canceled")).toBe(true);
    expect(cancel).toHaveBeenCalledTimes(33);
    expect(await availability.check(query())).toEqual({status: "canceled", revision: 1});
  } finally {resolve({status: "unchanged"}); availability.dispose(); seed.dispose();}
});

it("cancels work even if preparation reentrantly disposes its owner", async () => {
  const seed = new WorkbookRuntime({rows: 8, cols: 8}, () => {}), cancel = vi.fn();
  let availability: CellShiftAvailability;
  availability = new CellShiftAvailability(() => seed.read(), () => {
    availability.dispose();
    return {status: "pending", cancel, result: Promise.resolve({status: "unchanged"})};
  });
  try {
    expect(await availability.check(query(1))).toEqual({status: "canceled", revision: 0});
    expect(cancel).toHaveBeenCalledTimes(1);
  } finally {availability.dispose(); seed.dispose();}
});
