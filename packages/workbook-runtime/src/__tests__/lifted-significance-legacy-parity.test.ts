import {expect, it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

it("spills lifted ATAN2 and significance-rounding helpers, preserves per-cell errors, and recalculates after edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1");
    await write(1, 0, "-1");
    await write(2, 0, "0");
    await write(3, 0, "2");
    await write(0, 1, "0");
    await write(1, 1, "-1");
    await write(2, 1, "0");
    await write(3, 1, "2");
    await write(0, 2, "2.5");
    await write(1, 2, "-2.5");
    await write(2, 2, "0");
    await write(3, 2, "3.5");
    await write(0, 3, "2");
    await write(1, 3, "2");
    await write(2, 3, "5");
    await write(3, 3, "-2");
    await write(0, 4, "-5.5");
    await write(1, 4, "-5.5");
    await write(2, 4, "4.2");
    await write(3, 4, "0");
    await write(0, 5, "2");
    await write(1, 5, "2");
    await write(2, 5, "-2");
    await write(3, 5, "5");
    await write(0, 6, "-1");
    await write(1, 6, "0");
    await write(2, 6, "0");
    await write(3, 6, "0");
    await write(0, 7, "-4.3");
    await write(1, 7, "4.3");
    await write(2, 7, "0");
    await write(3, 7, "7.1");
    await write(0, 8, "-2");
    await write(1, 8, "2");
    await write(2, 8, "5");
    await write(3, 8, "0.5");
    await write(0, 9, "1.3");
    await write(1, 9, "-1.3");
    await write(2, 9, "0");
    await write(3, 9, "5");
    await write(0, 10, "0.2");
    await write(1, 10, "-0.2");
    await write(2, 10, "2");
    await write(3, 10, "-2");
    await write(0, 12, "=ATAN2(A1:A4,B1:B4)");
    await write(0, 13, "=CEILING(C1:C4,D1:D4)");
    await write(0, 14, "=FLOOR(C1:C4,D1:D4)");
    await write(0, 15, "=CEILING.MATH(E1:E4,F1:F4,G1:G4)");
    await write(0, 16, "=FLOOR.MATH(E1:E4,F1:F4,G1:G4)");
    await write(0, 17, "=CEILING.PRECISE(H1:H4,I1:I4)");
    await write(0, 18, "=ISO.CEILING(H1:H4)");
    await write(0, 19, "=FLOOR.PRECISE(H1:H4,I1:I4)");
    await write(0, 20, "=MROUND(J1:J4,K1:K4)");

    expect(number(runtime, 0, 12)).toBeCloseTo(0);
    expect(number(runtime, 1, 12)).toBeCloseTo((-3 * Math.PI) / 4);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 12})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 12})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.DIV0);
    expect(number(runtime, 3, 12)).toBeCloseTo(Math.PI / 4);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 12})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    expect(number(runtime, 0, 13)).toBe(4);
    expect(number(runtime, 1, 13)).toBe(-2);
    expect(number(runtime, 2, 13)).toBe(0);
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 13})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 3, col: 13})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);

    expect(number(runtime, 0, 14)).toBe(2);
    expect(number(runtime, 1, 14)).toBe(-4);
    expect(number(runtime, 2, 14)).toBe(0);
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 14})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 3, col: 14})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);

    expect(number(runtime, 0, 15)).toBe(-6);
    expect(number(runtime, 1, 15)).toBe(-4);
    expect(number(runtime, 2, 15)).toBe(6);
    expect(number(runtime, 3, 15)).toBe(0);

    expect(number(runtime, 0, 16)).toBe(-4);
    expect(number(runtime, 1, 16)).toBe(-6);
    expect(number(runtime, 2, 16)).toBe(4);
    expect(number(runtime, 3, 16)).toBe(0);

    expect(number(runtime, 0, 17)).toBe(-4);
    expect(number(runtime, 1, 17)).toBe(6);
    expect(number(runtime, 2, 17)).toBe(0);
    expect(number(runtime, 3, 17)).toBe(7.5);

    expect(number(runtime, 0, 18)).toBe(-4);
    expect(number(runtime, 1, 18)).toBe(5);
    expect(number(runtime, 2, 18)).toBe(0);
    expect(number(runtime, 3, 18)).toBe(8);

    expect(number(runtime, 0, 19)).toBe(-6);
    expect(number(runtime, 1, 19)).toBe(4);
    expect(number(runtime, 2, 19)).toBe(0);
    expect(number(runtime, 3, 19)).toBe(7);

    expect(number(runtime, 0, 20)).toBeCloseTo(1.4);
    expect(number(runtime, 1, 20)).toBeCloseTo(-1.4);
    expect(number(runtime, 2, 20)).toBe(0);
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 20})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 3, col: 20})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);

    await write(2, 1, "1");
    await write(3, 3, "2");
    await write(1, 6, "-1");
    await write(3, 8, "2");
    await write(3, 10, "2");

    expect(number(runtime, 2, 12)).toBeCloseTo(Math.PI / 2);
    expect(number(runtime, 3, 13)).toBe(4);
    expect(number(runtime, 3, 14)).toBe(2);
    expect(number(runtime, 1, 15)).toBe(-6);
    expect(number(runtime, 1, 16)).toBe(-4);
    expect(number(runtime, 3, 17)).toBe(8);
    expect(number(runtime, 3, 19)).toBe(6);
    expect(number(runtime, 3, 20)).toBe(6);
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
    if (result.status !== "committed") throw new Error("Expected significance math edit");
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks: fullPreset}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected significance math reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (let r = 0; r < 4; r++) for (let c = 0; c < Math.min(21, after.sheets[sheetId].gridCols); c++) {
        expect(loaded.runtime.snapshot().cell(sheetId, {row: r, col: c})).toEqual(runtime.snapshot().cell(sheetId, {row: r, col: c}));
      }
    } finally {loaded.runtime.dispose();}
  }
  try {await run(runtime, write);} finally {runtime.dispose();}
}
