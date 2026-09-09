import {expect, it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

it("spills lifted binary math helpers, preserves per-cell errors, and recalculates after edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "8");
    await write(1, 0, "1000");
    await write(2, 0, "10");
    await write(3, 0, "16");
    await write(0, 1, "2");
    await write(1, 1, "10");
    await write(2, 1, "1");
    await write(3, 1, "0");
    await write(0, 2, "10");
    await write(1, 2, "100");
    await write(2, 2, "-10");
    await write(3, 2, "1000");
    await write(0, 3, "10");
    await write(1, 3, "-10");
    await write(2, 3, "5");
    await write(3, 3, "7");
    await write(0, 4, "3");
    await write(1, 4, "3");
    await write(2, 4, "0");
    await write(3, 4, "-4");
    await write(0, 5, "2");
    await write(1, 5, "3");
    await write(2, 5, "4");
    await write(3, 5, "5");
    await write(0, 6, "2");
    await write(1, 6, "3");
    await write(2, 6, "0.5");
    await write(3, 6, "2");
    await write(0, 7, "5");
    await write(1, 7, "-10");
    await write(2, 7, "9");
    await write(3, 7, "1");
    await write(0, 8, "2");
    await write(1, 8, "3");
    await write(2, 8, "0");
    await write(3, 8, "-4");
    await write(0, 10, "=LOG(A1:A4,B1:B4)");
    await write(0, 11, "=LOG(C1:C4)");
    await write(0, 12, "=MOD(D1:D4,E1:E4)");
    await write(0, 13, "=POWER(F1:F4,G1:G4)");
    await write(0, 14, "=QUOTIENT(H1:H4,I1:I4)");

    expect(number(runtime, 0, 10)).toBeCloseTo(3);
    expect(number(runtime, 1, 10)).toBeCloseTo(3);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 10})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 10})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.DIV0);
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 10})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 3, col: 10})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 10})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    expect(number(runtime, 0, 11)).toBeCloseTo(1);
    expect(number(runtime, 1, 11)).toBeCloseTo(2);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 11})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 11})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);
    expect(number(runtime, 3, 11)).toBeCloseTo(3);

    expect(number(runtime, 0, 12)).toBe(1);
    expect(number(runtime, 1, 12)).toBe(2);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 12})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 12})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.DIV0);
    expect(number(runtime, 3, 12)).toBe(-1);

    expect(number(runtime, 0, 13)).toBe(4);
    expect(number(runtime, 1, 13)).toBe(27);
    expect(number(runtime, 2, 13)).toBe(2);
    expect(number(runtime, 3, 13)).toBe(25);

    expect(number(runtime, 0, 14)).toBe(2);
    expect(number(runtime, 1, 14)).toBe(-3);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 14})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 14})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.DIV0);
    expect(number(runtime, 3, 14)).toBe(0);

    await write(2, 1, "5");
    await write(3, 1, "2");
    await write(2, 2, "10000");
    await write(2, 4, "4");
    await write(2, 6, "3");
    await write(2, 8, "2");

    expect(number(runtime, 2, 10)).toBeCloseTo(Math.log(10) / Math.log(5));
    expect(number(runtime, 3, 10)).toBeCloseTo(4);
    expect(number(runtime, 2, 11)).toBeCloseTo(4);
    expect(number(runtime, 2, 12)).toBe(1);
    expect(number(runtime, 2, 13)).toBe(64);
    expect(number(runtime, 2, 14)).toBe(4);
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
    if (result.status !== "committed") throw new Error("Expected binary math edit");
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks: fullPreset}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected binary math reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (let r = 0; r < 4; r++) for (let c = 0; c < Math.min(15, after.sheets[sheetId].gridCols); c++) {
        expect(loaded.runtime.snapshot().cell(sheetId, {row: r, col: c})).toEqual(runtime.snapshot().cell(sheetId, {row: r, col: c}));
      }
    } finally {loaded.runtime.dispose();}
  }
  try {await run(runtime, write);} finally {runtime.dispose();}
}
