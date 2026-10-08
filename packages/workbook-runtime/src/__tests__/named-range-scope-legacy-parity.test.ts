import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
const sheet1Id = "sheet-1";
type Commit = (command: WorkbookCommand) => Promise<"committed" | "unchanged" | "rejected">;

it("resolves worksheet names before workbook names and isolates local renames", async () => {
  await scenario(async (runtime, commit) => {
    const sheet2Id = await addSheet(runtime, commit, "Sheet2");
    expect(await write(commit, sheet1Id, 0, 0, "3")).toBe("committed");
    expect(await write(commit, sheet2Id, 0, 0, "9")).toBe("committed");
    expect(await commit({kind: "name.setRange", name: "Rate",
      sheetId: sheet1Id,
      start: { row: 0, col: 0 },
      scope: { kind: "workbook" },
    })).toBe("committed");
    expect(await commit({kind: "name.setRange", name: "Rate",
      sheetId: sheet2Id,
      start: { row: 0, col: 0 },
      scope: { kind: "worksheet", sheetId: sheet2Id },
    })).toBe("committed");

    expect(await write(commit, sheet1Id, 0, 1, "=Rate")).toBe("committed");
    expect(await write(commit, sheet2Id, 0, 1, "=Rate")).toBe("committed");
    expect(unwrap(runtime.snapshot().cell(sheet1Id, {row: 0, col: 1})?.value)).toBe(3);
    expect(unwrap(runtime.snapshot().cell(sheet2Id, {row: 0, col: 1})?.value)).toBe(9);

    expect(await commit({kind: "name.rename", name: "Rate", newName: "LocalRate", scope: { kind: "worksheet", sheetId: sheet2Id }})).toBe("committed");
    expect(runtime.snapshot().cell(sheet1Id, {row: 0, col: 1})?.input).toBe("=Rate");
    expect(runtime.snapshot().cell(sheet2Id, {row: 0, col: 1})?.input).toBe("=LocalRate");
  });
});

it("renames qualified uses according to the definition they resolve to", async () => {
  await scenario(async (runtime, commit) => {
    expect(await commit({kind: "workbook.setSettings", settings: {workbookName: "WorkbookFile"}})).toBe("committed");
    const sheet2Id = await addSheet(runtime, commit, "Sheet2");
    expect(await write(commit, sheet1Id, 0, 0, "3")).toBe("committed");
    expect(await write(commit, sheet1Id, 1, 0, "7")).toBe("committed");
    expect(await write(commit, sheet2Id, 0, 0, "9")).toBe("committed");
    expect(await commit({kind: "name.setRange", name: "Rate",
      sheetId: sheet1Id,
      start: { row: 0, col: 0 },
      scope: { kind: "workbook" },
    })).toBe("committed");
    expect(await commit({kind: "name.setRange", name: "Rate",
      sheetId: sheet1Id,
      start: { row: 1, col: 0 },
      scope: { kind: "worksheet", sheetId: sheet1Id },
    })).toBe("committed");
    expect(await commit({kind: "name.setRange", name: "Rate",
      sheetId: sheet2Id,
      start: { row: 0, col: 0 },
      scope: { kind: "worksheet", sheetId: sheet2Id },
    })).toBe("committed");
    expect(await write(commit, sheet2Id, 1, 0, "=Sheet1!Rate")).toBe("committed");
    expect(await write(commit, sheet2Id, 2, 0, "=WorkbookFile!Rate")).toBe("committed");

    expect(await commit({kind: "name.rename", name: "Rate", newName: "GlobalRate"})).toBe("committed");
    expect(runtime.snapshot().cell(sheet2Id, {row: 1, col: 0})?.input).toBe("=Sheet1!Rate");
    expect(runtime.snapshot().cell(sheet2Id, {row: 2, col: 0})?.input).toBe("=WorkbookFile!GlobalRate");
    expect(unwrap(runtime.snapshot().cell(sheet2Id, {row: 2, col: 0})?.value)).toBe(3);

    expect(await commit({kind: "name.rename", name: "Rate", newName: "LocalRate", scope: { kind: "worksheet", sheetId: sheet1Id }})).toBe("committed");
    expect(runtime.snapshot().cell(sheet2Id, {row: 1, col: 0})?.input).toBe("=Sheet1!LocalRate");
    expect(unwrap(runtime.snapshot().cell(sheet2Id, {row: 1, col: 0})?.value)).toBe(7);
  });
});

it("does not rename LAMBDA parameters or their bound references", async () => {
  await scenario(async (runtime, commit) => {
    expect(await write(commit, sheet1Id, 0, 0, "2")).toBe("committed");
    expect(await commit({kind: "name.setRange", name: "Rate",
      sheetId: sheet1Id,
      start: { row: 0, col: 0 },
    })).toBe("committed");
    expect(await commit({kind: "name.setFormula", name: "Adder",
      refersTo: "=LAMBDA(Rate,TaxRate,Rate+TaxRate)",
      sheetId: sheet1Id,
      baseCell: {row: 0, col: 0},
    })).toBe("committed");
    expect(await write(commit, sheet1Id, 0, 1, "=Adder(2,3)")).toBe("committed");
    expect(unwrap(runtime.snapshot().cell(sheet1Id, {row: 0, col: 1})?.value)).toBe(5);

    expect(await commit({kind: "name.rename", name: "Rate", newName: "TaxRate"})).toBe("committed");
    expect(Object.values(runtime.snapshot().document().namedRanges).find(name => name.name === "Adder")?.refersTo)
      .toBe("=LAMBDA(Rate,TaxRate,Rate+TaxRate)");
    expect(unwrap(runtime.snapshot().cell(sheet1Id, {row: 0, col: 1})?.value)).toBe(5);
  });
});


it("persists worksheet scope and restores its formula resolution", async () => {
  await scenario(async (runtime, commit) => {
    let persistedState: unknown = null;
    const stop = runtime.subscribe(change => {persistedState = JSON.parse(JSON.stringify(change.after.document()));});
    try {
      expect(await write(commit, sheet1Id, 0, 0, "12")).toBe("committed");
      expect(await commit({kind: "name.setRange", name: "LocalInput", sheetId: sheet1Id, start: {row: 0, col: 0}, scope: {kind: "worksheet", sheetId: sheet1Id}})).toBe("committed");
      expect(await write(commit, sheet1Id, 0, 1, "=LocalInput*2")).toBe("committed");
      const restored = loadWorkbookRuntime(persistedState, {formulaFunctionPacks: fullPreset}, () => {});
      expect(restored.status).toBe("loaded");
      if (restored.status !== "loaded") throw new Error(JSON.stringify(restored));
      try {
        const restoredSheetId = restored.runtime.snapshot().document().sheetOrder[0];
        expect(Object.values(restored.runtime.snapshot().document().namedRanges).find(name => name.name === "LocalInput")?.scope).toEqual({kind: "worksheet", sheetId: restoredSheetId});
        expect(unwrap(restored.runtime.snapshot().cell(restoredSheetId, {row: 0, col: 1})?.value)).toBe(24);
      } finally {restored.runtime.dispose();}
    } finally {stop();}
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
