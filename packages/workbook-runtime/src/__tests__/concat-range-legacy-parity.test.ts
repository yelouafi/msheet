import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

it("concatenates range inputs into a single scalar cell without spilling", async () => {
  const sheetId = "sheet-1", runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: fullPreset}, () => {});
  const verify = (snapshot: ReturnType<typeof runtime.snapshot>, expected?: string) => {
    const cell = snapshot.cell(sheetId, {row: 0, col: 3});
    if (expected !== undefined) {
      expect(cell?.value).toBe(expected);
      expect(cell?.input).toBe('=CONCATENATE(A1:B2,"!")');
      expect(cell?.spill).toBeUndefined();
    }
    for (const coord of [{row: 0, col: 4}, {row: 1, col: 3}, {row: 1, col: 4}])
      expect(snapshot.cell(sheetId, coord)).toBeUndefined();
  };
  async function write(row: number, col: number, input: string, expected?: string) {
    const before = runtime.snapshot().document();
    const result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error("Expected CONCAT edit");
    verify(runtime.snapshot(), expected);
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    verify(runtime.snapshot(), expected);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks: fullPreset}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected CONCAT reload");
    try {expect(loaded.runtime.snapshot().document()).toEqual(after); verify(loaded.runtime.snapshot(), expected);}
    finally {loaded.runtime.dispose();}
  }
  try {
    await write(0, 0, "a1"); await write(0, 1, "b1"); await write(1, 0, "a2"); await write(1, 1, "b2");
    await write(0, 3, '=CONCAT(A1:B2,"!")', "a1b1a2b2!");
    await write(1, 1, "B2", "a1b1a2B2!");
  } finally {runtime.dispose();}
});
