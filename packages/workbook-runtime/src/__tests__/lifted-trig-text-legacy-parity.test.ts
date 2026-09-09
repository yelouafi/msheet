import {expect, it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

it("spills lifted unary trig helpers, preserves per-cell errors, and recalculates after edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "0");
    await write(1, 0, `${Math.PI / 6}`);
    await write(2, 0, `${Math.PI / 4}`);
    await write(3, 0, `${-Math.PI / 4}`);
    await write(0, 1, "0");
    await write(1, 1, `${Math.PI / 4}`);
    await write(2, 1, `${-Math.PI / 4}`);
    await write(3, 1, `${Math.PI}`);
    await write(0, 2, "-1");
    await write(1, 2, "-0.5");
    await write(2, 2, "0.5");
    await write(3, 2, "2");
    await write(0, 3, "-2");
    await write(1, 3, "-0.5");
    await write(2, 3, "0.5");
    await write(3, 3, "2");
    await write(0, 5, "0");
    await write(1, 5, `${Math.PI / 3}`);
    await write(2, 5, `${Math.PI / 2}`);
    await write(3, 5, `${Math.PI}`);
    await write(0, 6, "1");
    await write(1, 6, "2");
    await write(2, 6, "0.5");
    await write(3, 6, "3");
    await write(0, 7, "-0.5");
    await write(1, 7, "0");
    await write(2, 7, "0.5");
    await write(3, 7, "1");
    await write(0, 9, "=SIN(A1:A4)");
    await write(0, 10, "=ACOS(C1:C4)");
    await write(0, 11, "=COT(B1:B4)");
    await write(0, 12, "=SEC(F1:F4)");
    await write(0, 13, "=SINH(D1:D4)");
    await write(0, 14, "=ACOSH(G1:G4)");
    await write(0, 15, "=ATANH(H1:H4)");

    expect(value(runtime, 0, 9)).toBeCloseTo(0);
    expect(value(runtime, 1, 9)).toBeCloseTo(0.5);
    expect(value(runtime, 2, 9)).toBeCloseTo(Math.SQRT1_2);
    expect(value(runtime, 3, 9)).toBeCloseTo(-Math.SQRT1_2);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 9})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    expect(value(runtime, 0, 10)).toBeCloseTo(Math.PI);
    expect(value(runtime, 1, 10)).toBeCloseTo((2 * Math.PI) / 3);
    expect(value(runtime, 2, 10)).toBeCloseTo(Math.PI / 3);
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 10})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 3, col: 10})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);

    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 11})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 0, col: 11})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.DIV0);
    expect(value(runtime, 1, 11)).toBeCloseTo(1);
    expect(value(runtime, 2, 11)).toBeCloseTo(-1);
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 11})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 3, col: 11})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.DIV0);

    expect(value(runtime, 0, 12)).toBeCloseTo(1);
    expect(value(runtime, 1, 12)).toBeCloseTo(2);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 12})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 12})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.DIV0);
    expect(value(runtime, 3, 12)).toBeCloseTo(-1);

    expect(value(runtime, 0, 13)).toBeCloseTo(Math.sinh(-2));
    expect(value(runtime, 1, 13)).toBeCloseTo(Math.sinh(-0.5));
    expect(value(runtime, 2, 13)).toBeCloseTo(Math.sinh(0.5));
    expect(value(runtime, 3, 13)).toBeCloseTo(Math.sinh(2));

    expect(value(runtime, 0, 14)).toBeCloseTo(0);
    expect(value(runtime, 1, 14)).toBeCloseTo(Math.acosh(2));
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 14})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 14})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);
    expect(value(runtime, 3, 14)).toBeCloseTo(Math.acosh(3));

    expect(value(runtime, 0, 15)).toBeCloseTo(Math.atanh(-0.5));
    expect(value(runtime, 1, 15)).toBeCloseTo(0);
    expect(value(runtime, 2, 15)).toBeCloseTo(Math.atanh(0.5));
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 15})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 3, col: 15})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);

    await write(3, 0, "0");
    await write(3, 2, "0.5");
    await write(0, 1, `${Math.PI / 4}`);
    await write(2, 5, `${Math.PI / 3}`);
    await write(0, 3, "0");
    await write(2, 6, "4");
    await write(3, 7, "0.5");

    expect(value(runtime, 3, 9)).toBeCloseTo(0);
    expect(value(runtime, 3, 10)).toBeCloseTo(Math.PI / 3);
    expect(value(runtime, 0, 11)).toBeCloseTo(1);
    expect(value(runtime, 2, 12)).toBeCloseTo(2);
    expect(value(runtime, 0, 13)).toBeCloseTo(0);
    expect(value(runtime, 2, 14)).toBeCloseTo(Math.acosh(4));
    expect(value(runtime, 3, 15)).toBeCloseTo(Math.atanh(0.5));
  });
});

it("spills lifted LEFT results, preserves per-cell errors, and recalculates after length edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "alpha");
    await write(1, 0, "beta");
    await write(2, 0, "gamma");
    await write(0, 1, "1");
    await write(1, 1, "-1");
    await write(2, 1, "3");
    await write(0, 3, "=LEFT(A1:A3,B1:B3)");

    expect(value(runtime, 0, 3)).toBe("a");
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 3})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 1, col: 3})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.VALUE);
    expect(value(runtime, 2, 3)).toBe("gam");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    await write(1, 1, "2");

    expect(value(runtime, 0, 3)).toBe("a");
    expect(value(runtime, 1, 3)).toBe("be");
    expect(value(runtime, 2, 3)).toBe("gam");
  });
});

it("spills lifted RIGHT results with omitted defaults and recalculates after edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "alpha");
    await write(1, 0, "bet");
    await write(2, 0, "omic");
    await write(0, 3, "=RIGHT(A1:A3)");

    expect(value(runtime, 0, 3)).toBe("a");
    expect(value(runtime, 1, 3)).toBe("t");
    expect(value(runtime, 2, 3)).toBe("c");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    await write(1, 0, "buzz");

    expect(value(runtime, 0, 3)).toBe("a");
    expect(value(runtime, 1, 3)).toBe("z");
    expect(value(runtime, 2, 3)).toBe("c");
  });
});

function value(runtime: WorkbookRuntime, row: number, col: number) {
  const value = runtime.snapshot().cell(sheetId, {row, col})?.value;
  return value && typeof value === "object" && value.kind === "number" ? value.value : value;
}
async function scenario(run: (runtime: WorkbookRuntime, write: (row: number, col: number, input: string) => Promise<void>) => Promise<void>) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: fullPreset}, () => {});
  async function write(row: number, col: number, input: string) {
    const before = runtime.snapshot().document(), result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error("Expected trig/text edit");
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks: fullPreset}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected trig/text reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (let r = 0; r < 4; r++) for (let c = 0; c < Math.min(16, after.sheets[sheetId].gridCols); c++) {
        expect(loaded.runtime.snapshot().cell(sheetId, {row: r, col: c})).toEqual(runtime.snapshot().cell(sheetId, {row: r, col: c}));
      }
    } finally {loaded.runtime.dispose();}
  }
  try {await run(runtime, write);} finally {runtime.dispose();}
}
