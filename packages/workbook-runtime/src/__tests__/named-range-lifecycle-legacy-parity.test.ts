import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {ErrorType} from "@msheet/core/errors";
const sheet1Id = "sheet-1";
type Commit = (command: WorkbookCommand) => Promise<"committed" | "unchanged" | "rejected">;

it("re-evaluates formulas when a named range is defined later", async () => {
  await scenario(async (runtime, commit) => {
    expect(await write(commit, sheet1Id, 0, 0, "11")).toBe("committed");
    expect(await write(commit, sheet1Id, 0, 1, "=Revenue*2")).toBe("committed");

    let value = runtime.snapshot().cell(sheet1Id, {row: 0, col: 1})?.value;
    expect(value).toMatchObject({kind: "error"});
    expect((value as {readonly type: ErrorType}).type).toBe(ErrorType.NAME);

    expect(await commit({kind: "name.setRange", name: "Revenue",
      sheetId: sheet1Id,
      start: { row: 0, col: 0 },
    })).toBe("committed");
    expect(unwrap(runtime.snapshot().cell(sheet1Id, {row: 0, col: 1})?.value)).toBe(22);
  });
});

it("recalculates formulas when a named range is retargeted or removed", async () => {
  await scenario(async (runtime, commit) => {
    expect(await write(commit, sheet1Id, 0, 0, "3")).toBe("committed");
    expect(await write(commit, sheet1Id, 1, 0, "8")).toBe("committed");
    expect(await commit({kind: "name.setRange", name: "Revenue",
      sheetId: sheet1Id,
      start: { row: 0, col: 0 },
    })).toBe("committed");
    expect(await write(commit, sheet1Id, 0, 1, "=Revenue")).toBe("committed");
    expect(unwrap(runtime.snapshot().cell(sheet1Id, {row: 0, col: 1})?.value)).toBe(3);

    expect(await commit({kind: "name.setRange", name: "Revenue",
      sheetId: sheet1Id,
      start: { row: 1, col: 0 },
    })).toBe("committed");
    expect(unwrap(runtime.snapshot().cell(sheet1Id, {row: 0, col: 1})?.value)).toBe(8);

    expect(await commit({kind: "name.remove", name: "Revenue"})).toBe("committed");
    const value = runtime.snapshot().cell(sheet1Id, {row: 0, col: 1})?.value;
    expect(value).toMatchObject({kind: "error"});
    expect((value as {readonly type: ErrorType}).type).toBe(ErrorType.NAME);
  });
});

it("keeps workbook-scoped named ranges working across sheet renames", async () => {
  await scenario(async (runtime, commit) => {
    const inputSheetId = await addSheet(runtime, commit, "Sheet2");
    expect(await commit({kind: "sheet.rename", sheetId: inputSheetId, name: "Input"})).toBe("committed");
    expect(await write(commit, inputSheetId, 0, 0, "42")).toBe("committed");
    expect(await commit({kind: "name.setRange", name: "Budget",
      sheetId: inputSheetId,
      start: { row: 0, col: 0 },
    })).toBe("committed");

    expect(await write(commit, sheet1Id, 0, 0, "=Budget")).toBe("committed");
    expect(unwrap(runtime.snapshot().cell(sheet1Id, {row: 0, col: 0})?.value)).toBe(42);

    expect(await commit({kind: "sheet.rename", sheetId: inputSheetId, name: "Forecast"})).toBe("committed");
    expect(runtime.snapshot().cell(sheet1Id, {row: 0, col: 0})?.input).toBe("=Budget");
    expect(unwrap(runtime.snapshot().cell(sheet1Id, {row: 0, col: 0})?.value)).toBe(42);
  });
});

it("retains workbook names as #REF! when their target sheet is deleted", async () => {
  await scenario(async (runtime, commit) => {
    const sourceSheetId = await addSheet(runtime, commit, "Sheet2");
    expect(await write(commit, sourceSheetId, 0, 0, "25")).toBe("committed");
    expect(await commit({kind: "name.setRange", name: "Budget",
      sheetId: sourceSheetId,
      start: { row: 0, col: 0 },
    })).toBe("committed");
    expect(await write(commit, sheet1Id, 0, 0, "=Budget")).toBe("committed");
    expect(unwrap(runtime.snapshot().cell(sheet1Id, {row: 0, col: 0})?.value)).toBe(25);

    expect(await commit({kind: "sheet.delete", sheetId: sourceSheetId})).toBe("committed");
    const value = runtime.snapshot().cell(sheet1Id, {row: 0, col: 0})?.value;
    expect(value).toMatchObject({kind: "error"});
    expect((value as {readonly type: ErrorType}).type).toBe(ErrorType.REF);
    expect(Object.values(runtime.snapshot().document().namedRanges).find(name => name.name === "Budget")).toMatchObject({
      sheetId: sourceSheetId,
      referenceError: ErrorType.REF,
  });
  });
});

it("keeps deleted-sheet references in formula-defined names permanently broken", async () => {
  await scenario(async (runtime, commit) => {
    const sourceSheetId = await addSheet(runtime, commit, "Sheet2");
    expect(await commit({kind: "sheet.rename", sheetId: sourceSheetId, name: "Inputs"})).toBe("committed");
    expect(await write(commit, sourceSheetId, 0, 0, "25")).toBe("committed");
    expect(await commit({kind: "name.setFormula", name: "FormulaTarget",
      refersTo: "=Inputs!A1",
      sheetId: sheet1Id,
      baseCell: {row: 0, col: 0},
    })).toBe("committed");
    expect(await write(commit, sheet1Id, 0, 0, "=FormulaTarget")).toBe("committed");
    expect(unwrap(runtime.snapshot().cell(sheet1Id, {row: 0, col: 0})?.value)).toBe(25);

    expect(await commit({kind: "sheet.delete", sheetId: sourceSheetId})).toBe("committed");
    expect(Object.values(runtime.snapshot().document().namedRanges).find(name => name.name === "FormulaTarget")?.refersTo).toBe("=#REF!");
    let value = runtime.snapshot().cell(sheet1Id, {row: 0, col: 0})?.value;
    expect(value).toMatchObject({kind: "error"});
    expect((value as {readonly type: ErrorType}).type).toBe(ErrorType.REF);

    const replacementSheetId = await addSheet(runtime, commit, "Sheet2");
    expect(await commit({kind: "sheet.rename", sheetId: replacementSheetId, name: "Inputs"})).toBe("committed");
    expect(await write(commit, replacementSheetId, 0, 0, "99")).toBe("committed");
    value = runtime.snapshot().cell(sheet1Id, {row: 0, col: 0})?.value;
    expect(value).toMatchObject({kind: "error"});
    expect((value as {readonly type: ErrorType}).type).toBe(ErrorType.REF);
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
