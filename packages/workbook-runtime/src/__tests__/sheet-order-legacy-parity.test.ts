import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheet1Id = "sheet-1";
type Commit = (command: WorkbookCommand) => Promise<"committed" | "unchanged" | "rejected">;

it("reorders sheets without changing their identity, formulas, or native order", async () => {
  await scenario(async (runtime, commit) => {
    expect(await write(commit, sheet1Id, "100")).toBe("committed");
    const sheet2Id = await addSheet(runtime, commit, "Sheet2");
    const sheet3Id = await addSheet(runtime, commit, "Sheet3");
    expect(await write(commit, sheet3Id, "=Sheet1!A1")).toBe("committed");
    // First position is expressed by the existing first sheet identity.
    expect(await commit({kind: "sheet.moveBefore", sheetId: sheet3Id, beforeSheetId: sheet1Id})).toBe("committed");
    expect(runtime.snapshot().document().sheetOrder).toEqual([sheet3Id, sheet1Id, sheet2Id]);
    expect(runtime.snapshot().cell(sheet3Id, {row: 0, col: 0})?.input).toBe("=Sheet1!A1");
    expect(unwrap(runtime.snapshot().cell(sheet3Id, {row: 0, col: 0})?.value)).toBe(100);
    expect(await commit({kind: "sheet.moveBefore", sheetId: sheet3Id, beforeSheetId: sheet1Id})).toBe("unchanged");
    // Numeric destinations have been removed from this API. Both original
    // invalid indices remain rejected as malformed identity destinations.
    for (const beforeSheetId of [-1, 3]) {
      expect(await commit({kind: "sheet.moveBefore", sheetId: sheet3Id, beforeSheetId} as unknown as WorkbookCommand)).toBe("rejected");
    }
    expect(await commit({kind: "sheet.moveBefore", sheetId: "missing-sheet", beforeSheetId: sheet1Id})).toBe("rejected");
    expect(await commit({kind: "sheet.moveBefore", sheetId: sheet3Id, beforeSheetId: "missing-destination"})).toBe("rejected");
    const restored = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    expect(restored.sheetOrder).toEqual([sheet3Id, sheet1Id, sheet2Id]);
  });
});

const write = (commit: Commit, sheetId: string, input: string) => commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input}]});
async function addSheet(runtime: WorkbookRuntime, commit: Commit, name: string) {
  const before = runtime.snapshot().document().sheetOrder;
  expect(await commit({kind: "sheet.create", name})).toBe("committed");
  const added = runtime.snapshot().document().sheetOrder.filter(id => !before.includes(id));
  expect(added).toHaveLength(1);
  return added[0];
}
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
        expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toEqual(runtime.snapshot().cell(sheetId, {row: 0, col: 0}));
      }
    } finally {loaded.runtime.dispose();}
    return result.status;
  }
  try {await run(runtime, commit);} finally {runtime.dispose();}
}
