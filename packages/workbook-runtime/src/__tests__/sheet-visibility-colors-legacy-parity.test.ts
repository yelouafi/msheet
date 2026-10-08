import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheet1Id = "sheet-1";
type Commit = (command: WorkbookCommand) => Promise<"committed" | "unchanged" | "rejected">;

it("persists hidden sheets without removing them from workbook semantics", async () => {
  await scenario(async (runtime, commit) => {
    expect(await write(commit, sheet1Id, "100")).toBe("committed");
    const sheet2Id = await addSheet(runtime, commit);
    expect(await write(commit, sheet2Id, "=Sheet1!A1")).toBe("committed");
    const visibility = (id: string) => runtime.snapshot().document().sheets[id]?.visibility;
    expect(visibility(sheet1Id)).toBe("visible");
    expect(await commit({kind: "sheet.setVisibility", sheetId: sheet1Id, visibility: "hidden"})).toBe("committed");
    expect(visibility(sheet1Id)).toBe("hidden");
    expect(runtime.snapshot().document().sheetOrder).toEqual([sheet1Id, sheet2Id]);
    expect(unwrap(runtime.snapshot().cell(sheet2Id, {row: 0, col: 0})?.value)).toBe(100);
    expect(await commit({kind: "sheet.setVisibility", sheetId: sheet2Id, visibility: "hidden"})).toBe("rejected");
    expect(await commit({kind: "sheet.delete", sheetId: sheet2Id})).toBe("rejected");
    const restored = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    expect(restored.sheets[sheet1Id]?.visibility).toBe("hidden");
    expect(restored.sheets[sheet2Id]?.visibility).toBe("visible");
    expect(await commit({kind: "sheet.setVisibility", sheetId: sheet1Id, visibility: "visible"})).toBe("committed");
    expect(await commit({kind: "sheet.setVisibility", sheetId: sheet1Id, visibility: "visible"})).toBe("unchanged");
    expect(await commit({kind: "sheet.setVisibility", sheetId: "missing-sheet", visibility: "hidden"})).toBe("rejected");
  });
});

it("normalizes, persists, copies, and clears worksheet tab colors", async () => {
  await scenario(async (runtime, commit) => {
    const color = (id: string) => runtime.snapshot().document().sheets[id]?.tabColor;
    expect(color(sheet1Id)).toBeUndefined();
    expect(await commit({kind: "sheet.setTabColor", sheetId: sheet1Id, color: " #AbC "})).toBe("committed");
    expect(color(sheet1Id)).toBe("#aabbcc");
    expect(runtime.snapshot().document().sheets[sheet1Id]?.tabColor).toBe("#aabbcc");
    expect(await commit({kind: "sheet.setTabColor", sheetId: sheet1Id, color: "#AABBCC"})).toBe("unchanged");
    const beforeInvalidColor = runtime.snapshot().document();
    expect(await commit({kind: "sheet.setTabColor", sheetId: sheet1Id, color: "blue"})).toBe("rejected");
    expect(await commit({kind: "sheet.setTabColor", sheetId: "missing-sheet", color: "#123456"})).toBe("rejected");
    expect(runtime.snapshot().document()).toEqual(beforeInvalidColor);
    expect(await commit({kind: "sheet.duplicate", sheetId: sheet1Id, beforeSheetId: null})).toBe("committed");
    const copied = runtime.snapshot().document().sheetOrder.filter(id => id !== sheet1Id);
    expect(copied).toHaveLength(1);
    const copiedSheetId = copied[0];
    expect(color(copiedSheetId)).toBe("#aabbcc");
    const restored = JSON.parse(JSON.stringify(runtime.snapshot().document()));
    expect(restored.sheets[sheet1Id]?.tabColor).toBe("#aabbcc");
    expect(restored.sheets[copiedSheetId]?.tabColor).toBe("#aabbcc");
    expect(await commit({kind: "sheet.setTabColor", sheetId: sheet1Id, color: null})).toBe("committed");
    expect(color(sheet1Id)).toBeUndefined();
    expect(await commit({kind: "sheet.setTabColor", sheetId: sheet1Id, color: null})).toBe("unchanged");
    expect(runtime.snapshot().document().sheets["missing-sheet"]).toBeUndefined();
  });
});

const write = (commit: Commit, sheetId: string, input: string) => commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input}]});
async function addSheet(runtime: WorkbookRuntime, commit: Commit) {
  const before = runtime.snapshot().document().sheetOrder;
  expect(await commit({kind: "sheet.create", name: "Sheet2"})).toBe("committed");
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
