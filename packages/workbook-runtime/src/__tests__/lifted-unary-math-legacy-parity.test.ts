import {expect, it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

it("spills lifted unary math helpers, preserves per-cell NUM errors, and recalculates after edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "4");
    await write(1, 0, "9");
    await write(2, 0, "-1");
    await write(3, 0, "0");
    await write(0, 1, "0");
    await write(1, 1, "180");
    await write(2, 1, "-90");
    await write(3, 1, "360");
    await write(0, 2, "0");
    await write(1, 2, `${Math.PI}`);
    await write(2, 2, `${-Math.PI / 2}`);
    await write(3, 2, `${2 * Math.PI}`);
    await write(0, 4, "=SQRT(A1:A4)");
    await write(0, 5, "=SIGN(A1:A4)");
    await write(0, 6, "=LN(A1:A4)");
    await write(0, 7, "=LOG10(A1:A4)");
    await write(0, 8, "=RADIANS(B1:B4)");
    await write(0, 9, "=DEGREES(C1:C4)");
    await write(0, 10, "=EXP(A1:A4)");
    await write(0, 11, "=SQRTPI(A1:A4)");

    expect(number(runtime, 0, 4)).toBe(2);
    expect(number(runtime, 1, 4)).toBe(3);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 4})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 4})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);
    expect(number(runtime, 3, 4)).toBe(0);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    expect(number(runtime, 0, 5)).toBe(1);
    expect(number(runtime, 2, 5)).toBe(-1);
    expect(number(runtime, 3, 5)).toBe(0);

    expect(number(runtime, 0, 6)).toBeCloseTo(Math.log(4));
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 6})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 6})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 6})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 3, col: 6})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);

    expect(number(runtime, 0, 7)).toBeCloseTo(Math.log10(4));
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 7})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 7})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);

    expect(number(runtime, 1, 8)).toBeCloseTo(Math.PI);
    expect(number(runtime, 2, 8)).toBeCloseTo(-Math.PI / 2);
    expect(number(runtime, 3, 8)).toBeCloseTo(2 * Math.PI);

    expect(number(runtime, 1, 9)).toBeCloseTo(180);
    expect(number(runtime, 2, 9)).toBeCloseTo(-90);
    expect(number(runtime, 3, 9)).toBeCloseTo(360);

    expect(number(runtime, 0, 10)).toBeCloseTo(Math.exp(4));
    expect(number(runtime, 2, 10)).toBeCloseTo(Math.exp(-1));
    expect(number(runtime, 1, 11)).toBeCloseTo(Math.sqrt(9 * Math.PI));
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 11})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 11})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);

    await write(2, 0, "16");
    await write(1, 1, "90");
    await write(3, 2, `${Math.PI}`);

    expect(number(runtime, 2, 4)).toBe(4);
    expect(number(runtime, 2, 6)).toBeCloseTo(Math.log(16));
    expect(number(runtime, 2, 7)).toBeCloseTo(Math.log10(16));
    expect(number(runtime, 2, 10)).toBeCloseTo(Math.exp(16));
    expect(number(runtime, 2, 11)).toBeCloseTo(Math.sqrt(16 * Math.PI));
    expect(number(runtime, 1, 8)).toBeCloseTo(Math.PI / 2);
    expect(number(runtime, 3, 9)).toBeCloseTo(180);
  });
});

function number(runtime: WorkbookRuntime, row: number, col: number) {
  const value = runtime.snapshot().cell(sheetId, {row, col})?.value;
  expect(value).toMatchObject({kind: "number"});
  if (!value || typeof value !== "object" || value.kind !== "number") throw new Error("Expected numeric result");
  return value.value;
}
async function scenario(run: (runtime: WorkbookRuntime, write: (row: number, col: number, input: string) => Promise<void>) => Promise<void>) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: fullPreset}, () => {});
  async function write(row: number, col: number, input: string) {
    const before = runtime.snapshot().document(), result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row, col, input}]});
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw new Error("Expected unary math edit");
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks: fullPreset}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected unary math reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (let r = 0; r < 4; r++) for (let c = 0; c < Math.min(12, after.sheets[sheetId].gridCols); c++) {
        expect(loaded.runtime.snapshot().cell(sheetId, {row: r, col: c})).toEqual(runtime.snapshot().cell(sheetId, {row: r, col: c}));
      }
    } finally {loaded.runtime.dispose();}
  }
  try {await run(runtime, write);} finally {runtime.dispose();}
}
