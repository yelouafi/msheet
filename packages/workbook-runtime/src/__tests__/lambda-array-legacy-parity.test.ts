import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

it("spills MAKEARRAY results from the formula anchor", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 4, "=MAKEARRAY(2,3,LAMBDA(r,c,r*c))");

    expect(value(runtime, 0, 4)).toBe(1);
    expect(value(runtime, 0, 5)).toBe(2);
    expect(value(runtime, 0, 6)).toBe(3);
    expect(value(runtime, 1, 4)).toBe(2);
    expect(value(runtime, 1, 5)).toBe(4);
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

it("spills BYROW results from the formula anchor", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1");
    await write(0, 1, "2");
    await write(0, 2, "3");
    await write(1, 0, "4");
    await write(1, 1, "5");
    await write(1, 2, "6");

    await write(4, 4, "=BYROW(A1:C2,LAMBDA(row,MAX(row)))");

    expect(value(runtime, 4, 4)).toBe(3);
    expect(value(runtime, 5, 4)).toBe(6);
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 2,
    });
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 4})?.spill).toEqual({
      kind: "child",
      anchor: { row: 4, col: 4 },
    });
  });
});

it("spills BYCOL results from the formula anchor", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1");
    await write(0, 1, "2");
    await write(0, 2, "3");
    await write(1, 0, "4");
    await write(1, 1, "5");
    await write(1, 2, "6");

    await write(7, 4, "=BYCOL(A1:C2,LAMBDA(col,SUMSQ(col)))");

    expect(value(runtime, 7, 4)).toBe(17);
    expect(value(runtime, 7, 5)).toBe(29);
    expect(value(runtime, 7, 6)).toBe(45);
    expect(runtime.snapshot().cell(sheetId, {row: 7, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 1,
    });
    expect(runtime.snapshot().cell(sheetId, {row: 7, col: 6})?.spill).toEqual({
      kind: "child",
      anchor: { row: 7, col: 4 },
    });
  });
});

it("spills MAP results from the formula anchor", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1");
    await write(0, 1, "2");
    await write(0, 2, "3");
    await write(1, 0, "4");
    await write(1, 1, "5");
    await write(1, 2, "6");
    await write(0, 3, "10");
    await write(0, 4, "20");
    await write(0, 5, "30");
    await write(1, 3, "40");
    await write(1, 4, "50");
    await write(1, 5, "60");

    await write(4, 4, "=MAP(A1:C2,D1:F2,LAMBDA(a,b,a+b))");

    expect(value(runtime, 4, 4)).toBe(11);
    expect(value(runtime, 4, 5)).toBe(22);
    expect(value(runtime, 4, 6)).toBe(33);
    expect(value(runtime, 5, 4)).toBe(44);
    expect(value(runtime, 5, 5)).toBe(55);
    expect(value(runtime, 5, 6)).toBe(66);
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 6})?.spill).toEqual({
      kind: "child",
      anchor: { row: 4, col: 4 },
    });
  });
});

it("evaluates REDUCE results with omitted and explicit initial values", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1");
    await write(0, 1, "2");
    await write(0, 2, "3");
    await write(1, 0, "4");
    await write(1, 1, "5");
    await write(1, 2, "6");

    await write(4, 4, "=REDUCE(,A1:C2,LAMBDA(a,b,a+b^2))");
    await write(5, 4, "=REDUCE(10,A1:C2,LAMBDA(a,b,a+b))");

    expect(value(runtime, 4, 4)).toBe(91);
    expect(value(runtime, 5, 4)).toBe(31);
  });
});

it("spills SCAN results from the formula anchor", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1");
    await write(0, 1, "2");
    await write(0, 2, "3");
    await write(1, 0, "4");
    await write(1, 1, "5");
    await write(1, 2, "6");

    await write(7, 4, "=SCAN(1,A1:C2,LAMBDA(a,b,a*b))");

    expect(value(runtime, 7, 4)).toBe(1);
    expect(value(runtime, 7, 5)).toBe(2);
    expect(value(runtime, 7, 6)).toBe(6);
    expect(value(runtime, 8, 4)).toBe(24);
    expect(value(runtime, 8, 5)).toBe(120);
    expect(value(runtime, 8, 6)).toBe(720);
    expect(runtime.snapshot().cell(sheetId, {row: 7, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });
    expect(runtime.snapshot().cell(sheetId, {row: 8, col: 6})?.spill).toEqual({
      kind: "child",
      anchor: { row: 7, col: 4 },
    });
  });
});

it("recalculates lambda-array helpers after source edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1");
    await write(0, 1, "2");
    await write(0, 2, "3");
    await write(1, 0, "4");
    await write(1, 1, "5");
    await write(1, 2, "6");

    await write(4, 4, "=BYROW(A1:C2,LAMBDA(row,MAX(row)))");
    await write(7, 4, "=BYCOL(A1:C2,LAMBDA(col,SUM(col)))");
    await write(10, 4, "=MAP(A1:C2,LAMBDA(a,a*2))");
    await write(13, 4, "=REDUCE(10,A1:C2,LAMBDA(a,b,a+b))");
    await write(15, 4, "=SCAN(0,A1:C2,LAMBDA(a,b,a+b))");

    expect(value(runtime, 4, 4)).toBe(3);
    expect(value(runtime, 5, 4)).toBe(6);
    expect(value(runtime, 7, 4)).toBe(5);
    expect(value(runtime, 7, 5)).toBe(7);
    expect(value(runtime, 7, 6)).toBe(9);
    expect(value(runtime, 10, 4)).toBe(2);
    expect(value(runtime, 11, 5)).toBe(10);
    expect(value(runtime, 13, 4)).toBe(31);
    expect(value(runtime, 15, 4)).toBe(1);
    expect(value(runtime, 16, 5)).toBe(15);
    expect(value(runtime, 16, 6)).toBe(21);

    await write(1, 1, "50");

    expect(value(runtime, 4, 4)).toBe(3);
    expect(value(runtime, 5, 4)).toBe(50);
    expect(value(runtime, 7, 4)).toBe(5);
    expect(value(runtime, 7, 5)).toBe(52);
    expect(value(runtime, 7, 6)).toBe(9);
    expect(value(runtime, 10, 4)).toBe(2);
    expect(value(runtime, 11, 5)).toBe(100);
    expect(value(runtime, 13, 4)).toBe(76);
    expect(value(runtime, 15, 4)).toBe(1);
    expect(value(runtime, 16, 5)).toBe(60);
    expect(value(runtime, 16, 6)).toBe(66);
    expect(runtime.snapshot().cell(sheetId, {row: 10, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });
    expect(runtime.snapshot().cell(sheetId, {row: 16, col: 6})?.spill).toEqual({
      kind: "child",
      anchor: { row: 15, col: 4 },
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
    if (loaded.status !== "loaded") throw new Error("Expected lambda array reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (let r = 0; r < 17; r++) for (let c = 0; c < Math.min(7, after.sheets[sheetId].gridCols); c++) {
        expect(loaded.runtime.snapshot().cell(sheetId, {row: r, col: c})).toEqual(runtime.snapshot().cell(sheetId, {row: r, col: c}));
      }
    } finally {loaded.runtime.dispose();}
  }
  try {await run(runtime, write);} finally {runtime.dispose();}
}
