import { expect, it, vi } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { readStoredCell } from "../internal/cell-store";

it("publishes one complete sheet copy and restores exact versions through history", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 0, input: "5"}, {row: 1, col: 0, input: "=Sheet1!A1*2"},
  ]})).status).toBe("committed");
  const before = runtime.read().state;
  const listener = vi.fn(() => {
    expect(runtime.read().state.document.sheetOrder).toEqual(["sheet-2", "sheet-1"]);
    expect(readStoredCell(runtime.read().state.calculation.cells["sheet-2"]!, 1, 0)).toMatchObject({value: {value: {kind: "number", value: 10}}});
  });
  const unsubscribe = runtime.subscribe(listener);
  const copied = await runtime.execute({kind: "sheet.duplicate", sheetId: "sheet-1", beforeSheetId: "sheet-1"});
  unsubscribe();
  expect(copied.status).toBe("committed");
  if (copied.status !== "committed") throw new Error("Expected copy commit");
  expect(listener).toHaveBeenCalledTimes(1);
  const after = runtime.read().state;
  expect(after.document.sheets["sheet-2"]!.name).toBe("Sheet1 (2)");
  expect((await runtime.restore(copied.commit.history, "undo")).status).toBe("committed");
  expect(runtime.read().state).toBe(before);
  expect((await runtime.restore(copied.commit.history, "redo")).status).toBe("committed");
  expect(runtime.read().state).toBe(after);
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 0, input: "8"}]})).status).toBe("committed");
  expect(readStoredCell(runtime.read().state.calculation.cells["sheet-2"]!, 1, 0)).toMatchObject({value: {value: {kind: "number", value: 16}}});
  expect(runtime.read().state.document.sheets["sheet-1"]).toBe(before.document.sheets["sheet-1"]);
});

it("resolves queued identities and rejects a late batch failure without publishing a copy", async () => {
  const runtime = new WorkbookRuntime({rows: 20, cols: 10}, () => {});
  const creation = runtime.execute({kind: "sheet.create", name: "Destination"});
  const copying = runtime.execute({kind: "sheet.duplicate", sheetId: "sheet-1", beforeSheetId: "sheet-2"});
  expect((await creation).status).toBe("committed");
  expect((await copying).status).toBe("committed");
  expect(runtime.read().state.document.sheetOrder).toEqual(["sheet-1", "sheet-3", "sheet-2"]);
  const before = runtime.read().state, listener = vi.fn(), unsubscribe = runtime.subscribe(listener);
  expect(await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.duplicate", sheetId: "sheet-1", beforeSheetId: null},
    {kind: "sheet.duplicate", sheetId: "sheet-4", beforeSheetId: "missing"},
  ]})).toMatchObject({status: "rejected", code: "missingSheet"});
  expect(runtime.read().state).toBe(before);
  expect(listener).not.toHaveBeenCalled();
  unsubscribe();
  expect((await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.duplicate", sheetId: "sheet-1", beforeSheetId: null},
    {kind: "sheet.duplicate", sheetId: "sheet-4", beforeSheetId: null},
  ]})).status).toBe("committed");
  expect(runtime.read().state.document.sheetOrder).toEqual(["sheet-1", "sheet-3", "sheet-2", "sheet-4", "sheet-5"]);
});
