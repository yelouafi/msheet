import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {ErrorType} from "@msheet/core/errors";
const sheet1Id = "sheet-1";
type Commit = (command: WorkbookCommand) => Promise<"committed" | "unchanged" | "rejected">;

it("recalculates refs when a referenced sheet is removed", async () => {
  await scenario(async (runtime, commit) => {
    expect(await write(commit, sheet1Id, 0, 0, "123")).toBe("committed");
    const sheet2Id = await addSheet(runtime, commit, "Sheet2");
    expect(await write(commit, sheet2Id, 0, 0, "=Sheet1!A1")).toBe("committed");
    expect(await commit({kind: "sheet.delete", sheetId: sheet1Id})).toBe("committed");
    const value = runtime.snapshot().cell(sheet2Id, {row: 0, col: 0})?.value;
    expect(value).toMatchObject({kind: "error"});
    expect((value as {readonly type: ErrorType}).type).toBe(ErrorType.REF);
  });
});

it("evaluates workbook-scoped named ranges and tracks their dependencies", async () => {
  await scenario(async (runtime, commit) => {
    expect(await write(commit, sheet1Id, 0, 0, "5")).toBe("committed");
    expect(await write(commit, sheet1Id, 1, 0, "7")).toBe("committed");
    expect(await commit({kind: "name.setRange", name: "Sales", sheetId: sheet1Id, start: {row: 0, col: 0}, end: {row: 1, col: 0}})).toBe("committed");
    expect(await write(commit, sheet1Id, 0, 1, "=SUM(Sales)")).toBe("committed");
    expect(unwrap(runtime.snapshot().cell(sheet1Id, {row: 0, col: 1})?.value)).toBe(12);
    expect(await write(commit, sheet1Id, 1, 0, "9")).toBe("committed");
    expect(unwrap(runtime.snapshot().cell(sheet1Id, {row: 0, col: 1})?.value)).toBe(14);
  });
});

it("resolves worksheet- and workbook-qualified names without local shadowing", async () => {
  await scenario(async (runtime, commit) => {
    expect(await commit({kind: "workbook.setSettings", settings: {workbookName: "WorkbookFile"}})).toBe("committed");
    const sheet2Id = await addSheet(runtime, commit, "Sheet2");
    expect(await commit({kind: "sheet.rename", sheetId: sheet2Id, name: "Inputs"})).toBe("committed");
    expect(await write(commit, sheet1Id, 0, 0, "5")).toBe("committed");
    expect(await write(commit, sheet1Id, 1, 0, "7")).toBe("committed");
    expect(await write(commit, sheet2Id, 0, 0, "11")).toBe("committed");
    expect(await commit({kind: "name.setRange", name: "Rate", sheetId: sheet1Id, start: {row: 0, col: 0}, scope: {kind: "workbook"}})).toBe("committed");
    expect(await commit({kind: "name.setRange", name: "Rate", sheetId: sheet1Id, start: {row: 1, col: 0}, scope: {kind: "worksheet", sheetId: sheet1Id}})).toBe("committed");
    expect(await commit({kind: "name.setRange", name: "Rate", sheetId: sheet2Id, start: {row: 0, col: 0}, scope: {kind: "worksheet", sheetId: sheet2Id}})).toBe("committed");
    for (const [row, input] of ["=Rate", "=Sheet1!Rate", "=WorkbookFile!Rate", "=Typo!Rate", "=OtherWorkbook!Rate"].entries()) {
      expect(await write(commit, sheet2Id, row, 1, input)).toBe("committed");
    }
    expect(unwrap(runtime.snapshot().cell(sheet2Id, {row: 0, col: 1})?.value)).toBe(11);
    expect(unwrap(runtime.snapshot().cell(sheet2Id, {row: 1, col: 1})?.value)).toBe(7);
    expect(unwrap(runtime.snapshot().cell(sheet2Id, {row: 2, col: 1})?.value)).toBe(5);
    for (const row of [3, 4]) {
      const invalidQualifierValue = runtime.snapshot().cell(sheet2Id, {row, col: 1})?.value;
      expect(invalidQualifierValue).toMatchObject({kind: "error"});
      expect((invalidQualifierValue as {readonly type: ErrorType}).type).toBe(ErrorType.NAME);
    }
    expect(await write(commit, sheet1Id, 1, 0, "13")).toBe("committed");
    expect(await write(commit, sheet1Id, 0, 0, "17")).toBe("committed");
    expect(unwrap(runtime.snapshot().cell(sheet2Id, {row: 1, col: 1})?.value)).toBe(13);
    expect(unwrap(runtime.snapshot().cell(sheet2Id, {row: 2, col: 1})?.value)).toBe(17);
  });
});

const write = (commit: Commit, sheetId: string, row: number, col: number, input: string) => commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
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
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: fullPreset}, () => {});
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
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks: fullPreset}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected cross-sheet reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (const sheetId of after.sheetOrder) {
        for (let row = 0; row < 5; row++) for (let col = 0; col < 2; col++) {
          expect(loaded.runtime.snapshot().cell(sheetId, {row, col})).toEqual(runtime.snapshot().cell(sheetId, {row, col}));
        }
      }
    } finally {loaded.runtime.dispose();}
    return result.status;
  }
  try {await run(runtime, commit);} finally {runtime.dispose();}
}
