import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

it("spills TAKE results from the formula anchor", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1");
    await write(0, 1, "2");
    await write(0, 2, "3");
    await write(1, 0, "4");
    await write(1, 1, "5");
    await write(1, 2, "6");
    await write(2, 0, "7");
    await write(2, 1, "8");
    await write(2, 2, "9");

    await write(0, 4, "=TAKE(A1:C3,2)");

    expect(value(runtime, 0, 4)).toBe(1);
    expect(value(runtime, 0, 5)).toBe(2);
    expect(value(runtime, 0, 6)).toBe(3);
    expect(value(runtime, 1, 4)).toBe(4);
    expect(value(runtime, 1, 5)).toBe(5);
    expect(value(runtime, 1, 6)).toBe(6);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 6})?.spill).toEqual({
      kind: "child",
      anchor: { row: 0, col: 4 },
    });
  });
});

it("spills SEQUENCE results from the formula anchor and resizes with omitted rows", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 4, "=SEQUENCE(2,3,10,5)");

    expect(value(runtime, 0, 4)).toBe(10);
    expect(value(runtime, 0, 5)).toBe(15);
    expect(value(runtime, 0, 6)).toBe(20);
    expect(value(runtime, 1, 4)).toBe(25);
    expect(value(runtime, 1, 5)).toBe(30);
    expect(value(runtime, 1, 6)).toBe(35);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });

    await write(0, 4, "=SEQUENCE(,4,,2)");

    expect(value(runtime, 0, 4)).toBe(1);
    expect(value(runtime, 0, 5)).toBe(3);
    expect(value(runtime, 0, 6)).toBe(5);
    expect(value(runtime, 0, 7)).toBe(7);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 4})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 5})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 6})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 4,
      height: 1,
    });
  });
});

it("spills TRANSPOSE results from the formula anchor", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1");
    await write(0, 1, "2");
    await write(0, 2, "3");
    await write(1, 0, "4");
    await write(1, 1, "5");
    await write(1, 2, "6");

    await write(0, 4, "=TRANSPOSE(A1:C2)");

    expect(value(runtime, 0, 4)).toBe(1);
    expect(value(runtime, 0, 5)).toBe(4);
    expect(value(runtime, 1, 4)).toBe(2);
    expect(value(runtime, 1, 5)).toBe(5);
    expect(value(runtime, 2, 4)).toBe(3);
    expect(value(runtime, 2, 5)).toBe(6);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 3,
    });
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 5})?.spill).toEqual({
      kind: "child",
      anchor: { row: 0, col: 4 },
    });
  });
});

function value(runtime: WorkbookRuntime, row: number, col: number) {
  const value = runtime.snapshot().cell(sheetId, {row, col})?.value;
  return value && typeof value === "object" && value.kind === "number" ? value.value : value;
}
async function scenario(run: (runtime: WorkbookRuntime, write: (row: number, col: number, input: string) => Promise<void>) => Promise<void>) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: fullPreset}, () => {});
  async function write(row: number, col: number, input: string) {
    const before = runtime.snapshot(), result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    expect(["committed", "unchanged"]).toContain(result.status);
    const after = runtime.snapshot().document();
    if (result.status === "committed") {
      await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
      await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    } else expect(runtime.snapshot()).toBe(before);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks: fullPreset}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected shape array reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (let r = 0; r < 3; r++) for (let c = 0; c < Math.min(8, after.sheets[sheetId].gridCols); c++) {
        expect(loaded.runtime.snapshot().cell(sheetId, {row: r, col: c})).toEqual(runtime.snapshot().cell(sheetId, {row: r, col: c}));
      }
    } finally {loaded.runtime.dispose();}
  }
  try {await run(runtime, write);} finally {runtime.dispose();}
}
