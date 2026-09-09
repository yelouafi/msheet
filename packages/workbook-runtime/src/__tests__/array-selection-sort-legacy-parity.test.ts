import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

it("keeps nested lambda bindings isolated across MAP evaluations", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1");
    await write(0, 1, "2");
    await write(0, 2, "3");
    await write(1, 0, "4");
    await write(1, 1, "5");
    await write(1, 2, "6");

    await write(4,
      4,
      "=MAP(A1:C2,LAMBDA(a,a+SUM(MAP({1,2},LAMBDA(a,a)))))",
    );

    expect(value(runtime, 4, 4)).toBe(4);
    expect(value(runtime, 4, 5)).toBe(5);
    expect(value(runtime, 4, 6)).toBe(6);
    expect(value(runtime, 5, 4)).toBe(7);
    expect(value(runtime, 5, 5)).toBe(8);
    expect(value(runtime, 5, 6)).toBe(9);
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });
  });
});

it("spills TAKE results when the row-count argument is omitted", async () => {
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

    await write(0, 4, "=TAKE(A1:C3,,2)");

    expect(value(runtime, 0, 4)).toBe(1);
    expect(value(runtime, 0, 5)).toBe(2);
    expect(value(runtime, 1, 4)).toBe(4);
    expect(value(runtime, 1, 5)).toBe(5);
    expect(value(runtime, 2, 4)).toBe(7);
    expect(value(runtime, 2, 5)).toBe(8);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 3,
    });
  });
});

it("spills DROP results from the formula anchor", async () => {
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

    await write(0, 4, "=DROP(A1:C3,1,1)");

    expect(value(runtime, 0, 4)).toBe(5);
    expect(value(runtime, 0, 5)).toBe(6);
    expect(value(runtime, 1, 4)).toBe(8);
    expect(value(runtime, 1, 5)).toBe(9);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 2,
    });
  });
});

it("spills DROP results when the row-count argument is omitted", async () => {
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

    await write(0, 4, "=DROP(A1:C3,,1)");

    expect(value(runtime, 0, 4)).toBe(2);
    expect(value(runtime, 0, 5)).toBe(3);
    expect(value(runtime, 1, 4)).toBe(5);
    expect(value(runtime, 1, 5)).toBe(6);
    expect(value(runtime, 2, 4)).toBe(8);
    expect(value(runtime, 2, 5)).toBe(9);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 3,
    });
  });
});

it("spills CHOOSECOLS results from the formula anchor", async () => {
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

    await write(0, 4, "=CHOOSECOLS(A1:C3,3,1)");

    expect(value(runtime, 0, 4)).toBe(3);
    expect(value(runtime, 0, 5)).toBe(1);
    expect(value(runtime, 1, 4)).toBe(6);
    expect(value(runtime, 1, 5)).toBe(4);
    expect(value(runtime, 2, 4)).toBe(9);
    expect(value(runtime, 2, 5)).toBe(7);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 3,
    });
  });
});

it("spills CHOOSEROWS results from the formula anchor", async () => {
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

    await write(0, 4, "=CHOOSEROWS(A1:C3,3,1)");

    expect(value(runtime, 0, 4)).toBe(7);
    expect(value(runtime, 0, 5)).toBe(8);
    expect(value(runtime, 0, 6)).toBe(9);
    expect(value(runtime, 1, 4)).toBe(1);
    expect(value(runtime, 1, 5)).toBe(2);
    expect(value(runtime, 1, 6)).toBe(3);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });
  });
});

it("spills SORT results from the formula anchor", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "2");
    await write(0, 1, "b");
    await write(1, 0, "1");
    await write(1, 1, "c");
    await write(2, 0, "2");
    await write(2, 1, "a");

    await write(0, 4, "=SORT(A1:B3)");

    expect(value(runtime, 0, 4)).toBe(1);
    expect(value(runtime, 0, 5)).toBe("c");
    expect(value(runtime, 1, 4)).toBe(2);
    expect(value(runtime, 1, 5)).toBe("b");
    expect(value(runtime, 2, 4)).toBe(2);
    expect(value(runtime, 2, 5)).toBe("a");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 3,
    });
  });
});

it("spills SORTBY results from the formula anchor", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "2");
    await write(0, 1, "z");
    await write(1, 0, "1");
    await write(1, 1, "a");
    await write(2, 0, "2");
    await write(2, 1, "a");
    await write(3, 0, "1");
    await write(3, 1, "b");

    await write(0, 4, "=SORTBY(A1:B4,B1:B4,1,A1:A4,-1)");

    expect(value(runtime, 0, 4)).toBe(2);
    expect(value(runtime, 0, 5)).toBe("a");
    expect(value(runtime, 1, 4)).toBe(1);
    expect(value(runtime, 1, 5)).toBe("a");
    expect(value(runtime, 2, 4)).toBe(1);
    expect(value(runtime, 2, 5)).toBe("b");
    expect(value(runtime, 3, 4)).toBe(2);
    expect(value(runtime, 3, 5)).toBe("z");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 4,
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
    if (loaded.status !== "loaded") throw new Error("Expected selection/sort array reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (let r = 0; r < 6; r++) for (let c = 0; c < Math.min(7, after.sheets[sheetId].gridCols); c++) {
        expect(loaded.runtime.snapshot().cell(sheetId, {row: r, col: c})).toEqual(runtime.snapshot().cell(sheetId, {row: r, col: c}));
      }
    } finally {loaded.runtime.dispose();}
  }
  try {await run(runtime, write);} finally {runtime.dispose();}
}
