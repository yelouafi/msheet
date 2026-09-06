import { expect, it } from "vitest";
import { createWorkbookRuntime } from "../index";

it("resolves relative movement after preceding creation without losing a sheet", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Second"});
  const before = runtime.snapshot();
  const creation = runtime.execute({kind: "sheet.create", name: "Third", index: 0});
  const move = runtime.execute({kind: "sheet.moveBefore", sheetId: "sheet-1", beforeSheetId: null});
  await creation;
  const result = await move;
  expect(result.status).toBe("committed");
  expect(runtime.snapshot().sheets.map(sheet => sheet.id)).toEqual(["sheet-3", "sheet-2", "sheet-1"]);
  if (result.status !== "committed") throw new Error("Expected move");
  await runtime.restore(result.commit.history, "undo");
  expect(runtime.snapshot().sheets.map(sheet => sheet.id)).toEqual(["sheet-3", "sheet-1", "sheet-2"]);
  await runtime.restore(result.commit.history, "redo");
  expect(runtime.snapshot().sheets.map(sheet => sheet.id)).toEqual(["sheet-3", "sheet-2", "sheet-1"]);
  expect(before.sheets.map(sheet => sheet.id)).toEqual(["sheet-1", "sheet-2"]);
});

it("rejects vanished destinations and makes self/already-positioned moves true no-ops", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute({kind: "sheet.create", name: "Second"});
  const before = runtime.snapshot();
  for (const beforeSheetId of ["sheet-1", "sheet-2"]) {
    expect((await runtime.execute({kind: "sheet.moveBefore", sheetId: "sheet-1", beforeSheetId})).status).toBe("unchanged");
    expect(runtime.snapshot()).toBe(before);
  }
  const deletion = runtime.execute({kind: "sheet.delete", sheetId: "sheet-2"});
  const move = runtime.execute({kind: "sheet.moveBefore", sheetId: "sheet-1", beforeSheetId: "sheet-2"});
  await deletion;
  const current = runtime.snapshot();
  expect(await move).toMatchObject({status: "rejected", code: "missingDestinationSheet"});
  expect(runtime.snapshot()).toBe(current);
});
