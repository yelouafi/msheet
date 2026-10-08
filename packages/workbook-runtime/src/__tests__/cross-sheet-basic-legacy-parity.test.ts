import {expect, it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheet1Id = "sheet-1";
type Commit = (command: WorkbookCommand) => Promise<void>;

it("evaluates cross-sheet formulas", async () => {
  await scenario(async (runtime, commit) => {
    await write(commit, sheet1Id, "100");
    const sheet2Id = await addSheet(runtime, commit);
    expect(sheet2Id).not.toBe(sheet1Id);
    await write(commit, sheet2Id, "=Sheet1!A1");
    expect(unwrap(runtime.snapshot().cell(sheet2Id, {row: 0, col: 0})?.value ?? null)).toBe(100);
  });
});

it("re-evaluates unresolved sheet refs when a matching sheet is later added", async () => {
  await scenario(async (runtime, commit) => {
    await write(commit, sheet1Id, "=Sheet2!A1");
    let value = runtime.snapshot().cell(sheet1Id, {row: 0, col: 0})?.value;
    expect(value).toMatchObject({kind: "error"});
    expect((value as {readonly type: ErrorType}).type).toBe(ErrorType.REF);
    const sheet2Id = await addSheet(runtime, commit);
    await write(commit, sheet2Id, "42");
    value = runtime.snapshot().cell(sheet1Id, {row: 0, col: 0})?.value;
    expect(unwrap(value ?? null)).toBe(42);
  });
});

it("preserves refs when a referenced sheet is renamed", async () => {
  await scenario(async (runtime, commit) => {
    await write(commit, sheet1Id, "100");
    const sheet2Id = await addSheet(runtime, commit);
    await write(commit, sheet2Id, "=Sheet1!A1");
    await commit({kind: "sheet.rename", sheetId: sheet1Id, name: "Input Data"});
    const cell = runtime.snapshot().cell(sheet2Id, {row: 0, col: 0});
    expect(cell?.input).toBe("='Input Data'!A1");
    expect(unwrap(cell?.value ?? null)).toBe(100);
  });
});

const write = (commit: Commit, sheetId: string, input: string) => commit({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input}]});
async function addSheet(runtime: WorkbookRuntime, commit: Commit) {
  const before = runtime.snapshot().document().sheetOrder;
  await commit({kind: "sheet.create", name: "Sheet2"});
  const added = runtime.snapshot().document().sheetOrder.filter(id => !before.includes(id));
  expect(added).toHaveLength(1);
  return added[0];
}
function unwrap(value: unknown) {
  return value && typeof value === "object" && "kind" in value && value.kind === "number" && "value" in value ? value.value : value;
}
async function scenario(run: (runtime: WorkbookRuntime, commit: Commit) => Promise<void>) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10}, () => {});
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot();
    const result = await runtime.execute(command);
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error("Expected cross-sheet commit");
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
  }
  try {await run(runtime, commit);} finally {runtime.dispose();}
}
