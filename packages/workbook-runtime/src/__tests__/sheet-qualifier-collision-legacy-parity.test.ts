import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheet1Id = "sheet-1";
type Commit = (command: WorkbookCommand) => Promise<"committed" | "unchanged" | "rejected">;

it("rejects a sheet rename that would collide with the workbook qualifier", async () => {
  await scenario(async (runtime, commit) => {
    expect(await commit({kind: "workbook.setSettings", settings: {workbookName: "Book1"}})).toBe("committed");
    expect(await commit({kind: "cells.write", sheetId: sheet1Id, writes: [{row: 0, col: 0, input: "5"}]})).toBe("committed");
    expect(await commit({kind: "cells.write", sheetId: sheet1Id, writes: [{row: 1, col: 0, input: "7"}]})).toBe("committed");
    expect(await commit({kind: "name.setRange", name: "Rate", sheetId: sheet1Id, start: {row: 0, col: 0}, scope: {kind: "workbook"}})).toBe("committed");
    expect(await commit({kind: "name.setRange", name: "Rate", sheetId: sheet1Id, start: {row: 1, col: 0}, scope: {kind: "worksheet", sheetId: sheet1Id}})).toBe("committed");
    expect(await commit({kind: "cells.write", sheetId: sheet1Id, writes: [{row: 0, col: 1, input: "=Book1!Rate"}]})).toBe("committed");
    expect(unwrap(runtime.snapshot().cell(sheet1Id, {row: 0, col: 1})?.value)).toBe(5);
    expect(await commit({kind: "sheet.rename", sheetId: sheet1Id, name: "book1"})).toBe("rejected");
    expect(runtime.snapshot().sheet(sheet1Id).name).toBe("Sheet1");
    expect(runtime.snapshot().cell(sheet1Id, {row: 0, col: 1})?.input).toBe("=Book1!Rate");
    expect(unwrap(runtime.snapshot().cell(sheet1Id, {row: 0, col: 1})?.value)).toBe(5);
  });
});

it("reserves the workbook qualifier when allocating a copied sheet name", async () => {
  await scenario(async (runtime, commit) => {
    expect(await commit({kind: "sheet.rename", sheetId: sheet1Id, name: "Data"})).toBe("committed");
    expect(await commit({kind: "workbook.setSettings", settings: {workbookName: "Data (2)"}})).toBe("committed");
    expect(await commit({kind: "cells.write", sheetId: sheet1Id, writes: [{row: 0, col: 0, input: "5"}]})).toBe("committed");
    expect(await commit({kind: "cells.write", sheetId: sheet1Id, writes: [{row: 1, col: 0, input: "7"}]})).toBe("committed");
    expect(await commit({kind: "name.setRange", name: "Rate", sheetId: sheet1Id, start: {row: 0, col: 0}, scope: {kind: "workbook"}})).toBe("committed");
    expect(await commit({kind: "name.setRange", name: "Rate", sheetId: sheet1Id, start: {row: 1, col: 0}, scope: {kind: "worksheet", sheetId: sheet1Id}})).toBe("committed");
    expect(await commit({kind: "cells.write", sheetId: sheet1Id, writes: [{row: 0, col: 1, input: "='Data (2)'!Rate"}]})).toBe("committed");
    expect(unwrap(runtime.snapshot().cell(sheet1Id, {row: 0, col: 1})?.value)).toBe(5);
    expect(await commit({kind: "sheet.duplicate", sheetId: sheet1Id, beforeSheetId: null})).toBe("committed");
    const copiedSheetId = runtime.snapshot().document().sheetOrder.find(id => id !== sheet1Id);
    expect(copiedSheetId).toBeDefined();
    expect(runtime.snapshot().sheet(copiedSheetId!).name).toBe("Data (3)");
    expect(runtime.snapshot().cell(sheet1Id, {row: 0, col: 1})?.input).toBe("='Data (2)'!Rate");
    expect(unwrap(runtime.snapshot().cell(sheet1Id, {row: 0, col: 1})?.value)).toBe(5);
  });
});

function unwrap(value: unknown) {
  return value && typeof value === "object" && "kind" in value && value.kind === "number" && "value" in value ? value.value : value;
}
async function scenario(run: (runtime: WorkbookRuntime, commit: Commit) => Promise<void>) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  async function commit(command: WorkbookCommand): ReturnType<Commit> {
    const before = runtime.snapshot();
    const result = await runtime.execute(command);
    if (result.status !== "committed") {
      expect(runtime.snapshot()).toBe(before);
      return result.status;
    }
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo");
    expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected cross-sheet reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (const sheetId of after.sheetOrder) {
        for (let row = 0; row < 10; row++) for (let col = 0; col < 4; col++) {
          expect(loaded.runtime.snapshot().cell(sheetId, {row, col})).toEqual(runtime.snapshot().cell(sheetId, {row, col}));
        }
      }
    } finally {loaded.runtime.dispose();}
    return result.status;
  }
  try {await run(runtime, commit);} finally {runtime.dispose();}
}
