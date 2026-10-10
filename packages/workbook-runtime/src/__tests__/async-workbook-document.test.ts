import {expect, it, vi} from "vitest";
import {createWorkbookRuntime} from "../index";

it("materializes a retained document across yields without reading subsequent live edits", async () => {
  const runtime = createWorkbookRuntime({rows: 600, cols: 2}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 500}, (_, row) => ({row, col: 0, input: String(row)}))});
  const snapshot = runtime.snapshot(), expected = snapshot.document();
  let release!: () => void;
  const schedule = vi.fn().mockImplementationOnce(() => new Promise<void>(resolve => {release = resolve;})).mockResolvedValue(undefined);
  let completed = false;
  const pending = snapshot.documentAsync(schedule).then(document => {completed = true; return document;});
  expect(schedule).toHaveBeenCalledOnce(); expect(completed).toBe(false);
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "changed"}]});
  runtime.dispose(); release();
  const document = await pending;
  expect(document).toEqual(expected); expect(schedule.mock.calls.length).toBeGreaterThan(1);
  expect(Object.isFrozen(document.sheets["sheet-1"].cells)).toBe(true);
  expect(Object.isFrozen(document.sheets["sheet-1"].cells[0])).toBe(true);
});

it("rejects a failed scheduler without publishing partial data or poisoning the retained snapshot", async () => {
  const runtime = createWorkbookRuntime({rows: 300, cols: 1}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: Array.from({length: 300}, (_, row) => ({row, col: 0, input: "text"}))});
  const snapshot = runtime.snapshot(); runtime.dispose();
  await expect(snapshot.documentAsync(async () => {throw Error("scheduler failed");})).rejects.toThrow("scheduler failed");
  expect(await snapshot.documentAsync(async () => {})).toEqual(snapshot.document());
});

it("exports a document larger than the calculation limits across asynchronous batches", async () => {
  const runtime = createWorkbookRuntime({rows: 200, cols: 1, calculationLimits: {maxMaterializedCells: 300}}, () => {});
  for (let row = 0; row < 200; row++) expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row, col: 0, input: "text"}]})).status).toBe("committed");
  const snapshot = runtime.snapshot(); runtime.dispose();
  const direct = snapshot.document();
  expect(direct.sheets["sheet-1"].cells).toHaveLength(200);
  const schedule = vi.fn(async () => {});
  expect(await snapshot.documentAsync(schedule)).toEqual(direct);
  expect(schedule).toHaveBeenCalled();
});
