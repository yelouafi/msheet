import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
const sheetId = "sheet-1";
const write = (sheetId: string, row: number, col: number, input: string) => ({kind: "cells.write" as const, sheetId, writes: [{row, col, input}]});
function reload(runtime: ReturnType<typeof createWorkbookRuntime>) {
  const document = runtime.snapshot().document(), loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(document)), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(document); loaded.runtime.dispose();}
}
it("grows ordinary writes beyond a 4x4 grid and rejects hostile follow-ups atomically", async () => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
  try {
    expect((await runtime.execute(write(sheetId, 4, 0, "outside"))).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId)).toMatchObject({rows: 5, columns: 4});
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 0})?.input).toBe("outside");
    const before = runtime.snapshot();
    for (const hostile of [write(sheetId, Number.MAX_SAFE_INTEGER, 0, "hostile"), write("missing-sheet", 0, 0, "hostile")]) {
      expect((await runtime.execute({kind: "workbook.batch", commands: [write(sheetId, 0, 0, "must-not-commit"), hostile]})).status).toBe("rejected");
      expect(runtime.snapshot().document()).toEqual(before.document()); expect(runtime.snapshot().revision).toBe(before.revision);
    }
    expect((await runtime.execute(write(sheetId, 3, 3, "boundary"))).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId)).toMatchObject({rows: 5, columns: 4});
    expect((await runtime.execute(write(sheetId, 5, 4, "direct expansion"))).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId)).toMatchObject({rows: 6, columns: 5});
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 3})?.input).toBe("boundary");
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 4})?.input).toBe("direct expansion"); reload(runtime);
  } finally {runtime.dispose();}
});
it("grows multiple worksheets together and rolls back the whole write batch on invalid coordinates", async () => {
  const runtime = createWorkbookRuntime({rows: 4, cols: 4}, () => {});
  try {
    expect((await runtime.execute({kind: "sheet.create", name: "Other"})).status).toBe("committed");
    const before = runtime.snapshot(), commands = [write(sheetId, 6, 0, "first"), write("sheet-2", 0, 7, "second")];
    expect((await runtime.execute({kind: "workbook.batch", commands: [...commands, write("sheet-2", Number.MAX_SAFE_INTEGER, 0, "hostile")]})).status).toBe("rejected");
    expect(runtime.snapshot().document()).toEqual(before.document()); expect(runtime.snapshot().revision).toBe(before.revision);
    const result = await runtime.execute({kind: "workbook.batch", commands});
    if (result.status !== "committed") throw new Error("Expected growth");
    const after = runtime.snapshot().document();
    expect(runtime.snapshot().sheet(sheetId)).toMatchObject({rows: 7, columns: 4});
    expect(runtime.snapshot().sheet("sheet-2")).toMatchObject({rows: 4, columns: 8});
    expect(runtime.snapshot().cell(sheetId, {row: 6, col: 0})?.input).toBe("first");
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 7})?.input).toBe("second");
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after); reload(runtime);
  } finally {runtime.dispose();}
});
