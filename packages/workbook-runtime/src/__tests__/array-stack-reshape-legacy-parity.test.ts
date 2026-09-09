import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";
import {ErrorType} from "@msheet/core/errors";
const sheetId = "sheet-1";

it("spills HSTACK results from the formula anchor and pads shorter inputs with #N/A", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1");
    await write(0, 1, "2");
    await write(1, 0, "3");
    await write(1, 1, "4");
    await write(2, 0, "5");
    await write(2, 1, "6");
    await write(0, 3, "10");
    await write(0, 4, "20");
    await write(1, 3, "30");
    await write(1, 4, "40");
    await write(0, 6, "100");

    await write(4, 0, "=HSTACK(A1:B3,D1:E2,G1)");

    expect(value(runtime, 4, 0)).toBe(1);
    expect(value(runtime, 4, 1)).toBe(2);
    expect(value(runtime, 4, 2)).toBe(10);
    expect(value(runtime, 4, 3)).toBe(20);
    expect(value(runtime, 4, 4)).toBe(100);
    expect(value(runtime, 5, 0)).toBe(3);
    expect(value(runtime, 5, 1)).toBe(4);
    expect(value(runtime, 5, 2)).toBe(30);
    expect(value(runtime, 5, 3)).toBe(40);
    expect(value(runtime, 6, 0)).toBe(5);
    expect(value(runtime, 6, 1)).toBe(6);
    expect(value(runtime, 5, 4)).toMatchObject({kind: "error"});
    expect((value(runtime, 5, 4) as {readonly type: ErrorType}).type).toBe(ErrorType.NA);
    expect(value(runtime, 6, 2)).toMatchObject({kind: "error"});
    expect((value(runtime, 6, 2) as {readonly type: ErrorType}).type).toBe(ErrorType.NA);
    expect(value(runtime, 6, 3)).toMatchObject({kind: "error"});
    expect((value(runtime, 6, 3) as {readonly type: ErrorType}).type).toBe(ErrorType.NA);
    expect(value(runtime, 6, 4)).toMatchObject({kind: "error"});
    expect((value(runtime, 6, 4) as {readonly type: ErrorType}).type).toBe(ErrorType.NA);
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 0})?.spill).toEqual({
      kind: "anchor",
      width: 5,
      height: 3,
    });
    expect(runtime.snapshot().cell(sheetId, {row: 6, col: 4})?.spill).toEqual({
      kind: "child",
      anchor: { row: 4, col: 0 },
    });
  });
});

it("spills VSTACK results from the formula anchor and pads narrower inputs with #N/A", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1");
    await write(0, 1, "2");
    await write(1, 0, "3");
    await write(1, 1, "4");
    await write(2, 0, "5");
    await write(2, 1, "6");
    await write(0, 3, "10");
    await write(0, 4, "20");
    await write(0, 5, "30");
    await write(1, 3, "40");
    await write(1, 4, "50");
    await write(1, 5, "60");
    await write(0, 7, "100");

    await write(4, 0, "=VSTACK(A1:B3,D1:F2,H1)");

    expect(value(runtime, 4, 0)).toBe(1);
    expect(value(runtime, 4, 1)).toBe(2);
    expect(value(runtime, 5, 0)).toBe(3);
    expect(value(runtime, 5, 1)).toBe(4);
    expect(value(runtime, 6, 0)).toBe(5);
    expect(value(runtime, 6, 1)).toBe(6);
    expect(value(runtime, 7, 0)).toBe(10);
    expect(value(runtime, 7, 1)).toBe(20);
    expect(value(runtime, 7, 2)).toBe(30);
    expect(value(runtime, 8, 0)).toBe(40);
    expect(value(runtime, 8, 1)).toBe(50);
    expect(value(runtime, 8, 2)).toBe(60);
    expect(value(runtime, 9, 0)).toBe(100);
    expect(value(runtime, 4, 2)).toMatchObject({kind: "error"});
    expect((value(runtime, 4, 2) as {readonly type: ErrorType}).type).toBe(ErrorType.NA);
    expect(value(runtime, 5, 2)).toMatchObject({kind: "error"});
    expect((value(runtime, 5, 2) as {readonly type: ErrorType}).type).toBe(ErrorType.NA);
    expect(value(runtime, 6, 2)).toMatchObject({kind: "error"});
    expect((value(runtime, 6, 2) as {readonly type: ErrorType}).type).toBe(ErrorType.NA);
    expect(value(runtime, 9, 1)).toMatchObject({kind: "error"});
    expect((value(runtime, 9, 1) as {readonly type: ErrorType}).type).toBe(ErrorType.NA);
    expect(value(runtime, 9, 2)).toMatchObject({kind: "error"});
    expect((value(runtime, 9, 2) as {readonly type: ErrorType}).type).toBe(ErrorType.NA);
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 0})?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 6,
    });
    expect(runtime.snapshot().cell(sheetId, {row: 9, col: 2})?.spill).toEqual({
      kind: "child",
      anchor: { row: 4, col: 0 },
    });
  });
});

it("spills TOCOL results from the formula anchor", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1");
    await write(0, 1, "2");
    await write(0, 2, "3");
    await write(1, 0, "4");
    await write(1, 1, "5");
    await write(1, 2, "6");

    await write(0, 4, "=TOCOL(A1:C2)");

    expect(value(runtime, 0, 4)).toBe(1);
    expect(value(runtime, 1, 4)).toBe(2);
    expect(value(runtime, 2, 4)).toBe(3);
    expect(value(runtime, 3, 4)).toBe(4);
    expect(value(runtime, 4, 4)).toBe(5);
    expect(value(runtime, 5, 4)).toBe(6);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 6,
    });
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 4})?.spill).toEqual({
      kind: "child",
      anchor: { row: 0, col: 4 },
    });
  });
});

it("spills TOROW results from the formula anchor with ignore and column-scan options", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1");
    await write(0, 2, "3");
    await write(1, 0, "4");
    await write(1, 1, "=NA()");
    await write(1, 2, "6");

    await write(4, 0, "=TOROW(A1:C2,3,TRUE)");

    expect(value(runtime, 4, 0)).toBe(1);
    expect(value(runtime, 4, 1)).toBe(4);
    expect(value(runtime, 4, 2)).toBe(3);
    expect(value(runtime, 4, 3)).toBe(6);
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 0})?.spill).toEqual({
      kind: "anchor",
      width: 4,
      height: 1,
    });
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 3})?.spill).toEqual({
      kind: "child",
      anchor: { row: 4, col: 0 },
    });
  });
});

it("spills WRAPROWS results from the formula anchor and pads the last row", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1");
    await write(0, 1, "2");
    await write(0, 2, "3");
    await write(0, 3, "4");
    await write(0, 4, "5");

    await write(4, 0, '=WRAPROWS(A1:E1,3,"x")');

    expect(value(runtime, 4, 0)).toBe(1);
    expect(value(runtime, 4, 1)).toBe(2);
    expect(value(runtime, 4, 2)).toBe(3);
    expect(value(runtime, 5, 0)).toBe(4);
    expect(value(runtime, 5, 1)).toBe(5);
    expect(value(runtime, 5, 2)).toBe("x");
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 0})?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 2})?.spill).toEqual({
      kind: "child",
      anchor: { row: 4, col: 0 },
    });
  });
});

it("spills WRAPCOLS results from the formula anchor and pads the last column", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1");
    await write(0, 1, "2");
    await write(0, 2, "3");
    await write(0, 3, "4");
    await write(0, 4, "5");

    await write(7, 0, "=WRAPCOLS(A1:E1,2)");

    expect(value(runtime, 7, 0)).toBe(1);
    expect(value(runtime, 8, 0)).toBe(2);
    expect(value(runtime, 7, 1)).toBe(3);
    expect(value(runtime, 8, 1)).toBe(4);
    expect(value(runtime, 7, 2)).toBe(5);
    expect(value(runtime, 8, 2)).toMatchObject({kind: "error"});
    expect((value(runtime, 8, 2) as {readonly type: ErrorType}).type).toBe(ErrorType.NA);
    expect(runtime.snapshot().cell(sheetId, {row: 7, col: 0})?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });
    expect(runtime.snapshot().cell(sheetId, {row: 8, col: 2})?.spill).toEqual({
      kind: "child",
      anchor: { row: 7, col: 0 },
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
    if (loaded.status !== "loaded") throw new Error("Expected stack/reshape array reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (let r = 0; r < 10; r++) for (let c = 0; c < Math.min(8, after.sheets[sheetId].gridCols); c++) {
        expect(loaded.runtime.snapshot().cell(sheetId, {row: r, col: c})).toEqual(runtime.snapshot().cell(sheetId, {row: r, col: c}));
      }
    } finally {loaded.runtime.dispose();}
  }
  try {await run(runtime, write);} finally {runtime.dispose();}
}
