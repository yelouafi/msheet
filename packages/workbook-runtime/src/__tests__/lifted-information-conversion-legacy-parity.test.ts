import {expect, it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

it("spills lifted information, math-special, and conversion helpers and recalculates after edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "2.5");
    await write(1, 0, "-1");
    await write(2, 0, "0");
    await write(3, 0, "oops");
    await write(0, 1, "0");
    await write(1, 1, "1");
    await write(2, 1, "-1");
    await write(3, 1, "oops");
    await write(0, 2, "255");
    await write(1, 2, "15");
    await write(2, 2, "16.9");
    await write(0, 3, "16");
    await write(1, 3, "2");
    await write(2, 3, "2");
    await write(0, 4, "0");
    await write(1, 4, "10");
    await write(2, 4, "0");
    await write(0, 5, "15");
    await write(1, 5, "255");
    await write(2, 5, "512");
    await write(0, 6, "8");
    await write(1, 6, "8");
    await write(2, 6, "2");
    await write(0, 8, "=ISEVEN(A1:A4)");
    await write(0, 9, "=ERF.PRECISE(B1:B4)");
    await write(0, 10, "=BASE(C1:C3,D1:D3,E1:E3)");
    await write(0, 11, "=DEC2BIN(F1:F3,G1:G3)");

    expect(value(runtime, 0, 8)).toBe(true);
    expect(value(runtime, 1, 8)).toBe(false);
    expect(value(runtime, 2, 8)).toBe(true);
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 8})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 3, col: 8})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.VALUE);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 8})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    expect(value(runtime, 0, 9)).toBeCloseTo(0, 12);
    expect(value(runtime, 1, 9)).toBeCloseTo(0.8427007929497149, 12);
    expect(value(runtime, 2, 9)).toBeCloseTo(-0.8427007929497149, 12);
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 9})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 3, col: 9})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.VALUE);

    expect(value(runtime, 0, 10)).toBe("FF");
    expect(value(runtime, 1, 10)).toBe("0000001111");
    expect(value(runtime, 2, 10)).toBe("10000");

    expect(value(runtime, 0, 11)).toBe("00001111");
    expect(value(runtime, 1, 11)).toBe("11111111");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 11})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 11})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NUM);

    await write(3, 0, "3");
    await write(3, 1, "2");
    await write(2, 2, "31");
    await write(2, 5, "31");
    await write(2, 6, "8");

    expect(value(runtime, 3, 8)).toBe(false);
    expect(value(runtime, 3, 9)).toBeCloseTo(0.9953222650189527, 12);
    expect(value(runtime, 2, 10)).toBe("11111");
    expect(value(runtime, 2, 11)).toBe("00011111");
  });
});

it("spills lifted CONVERT results and recalculates after unit edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1");
    await write(1, 0, "68");
    await write(2, 0, "1");
    await write(3, 0, "1");
    await write(0, 1, "km");
    await write(1, 1, "F");
    await write(2, 1, "bogus");
    await write(3, 1, "1");
    await write(0, 2, "m");
    await write(1, 2, "C");
    await write(2, 2, "m");
    await write(3, 2, "m");
    await write(0, 4, "=CONVERT(A1:A4,B1:B4,C1:C4)");

    expect(value(runtime, 0, 4)).toBe(1000);
    expect(value(runtime, 1, 4)).toBeCloseTo(20, 12);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 4})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 4})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NA);
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 4})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 3, col: 4})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.VALUE);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    await write(2, 1, "kg");
    await write(2, 2, "g");
    await write(3, 1, "mi");

    expect(value(runtime, 2, 4)).toBe(1000);
    expect(value(runtime, 3, 4)).toBeCloseTo(1609.344, 12);
  });
});

it("spills lifted information predicates and error types with per-cell results", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "=TRUE");
    await write(1, 0, "hello");
    await write(2, 0, "=NA()");
    await write(3, 0, "=1/0");
    await write(0, 1, "=ISLOGICAL(A1:A4)");
    await write(0, 2, "=ISNONTEXT(A1:A4)");
    await write(0, 3, "=ERROR.TYPE(A1:A4)");

    expect(value(runtime, 0, 1)).toBe(true);
    expect(value(runtime, 1, 1)).toBe(false);
    expect(value(runtime, 2, 1)).toBe(false);
    expect(value(runtime, 3, 1)).toBe(false);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    expect(value(runtime, 0, 2)).toBe(true);
    expect(value(runtime, 1, 2)).toBe(false);
    expect(value(runtime, 2, 2)).toBe(true);
    expect(value(runtime, 3, 2)).toBe(true);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 2})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NA);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 3})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 1, col: 3})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NA);
    expect(value(runtime, 2, 3)).toBe(7);
    expect(value(runtime, 3, 3)).toBe(2);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    await write(1, 0, "=TRUE");

    expect(value(runtime, 1, 1)).toBe(true);
    expect(value(runtime, 1, 2)).toBe(true);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 3})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 1, col: 3})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NA);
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
    if (loaded.status !== "loaded") throw new Error("Expected information/conversion array reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (let r = 0; r < 4; r++) for (let c = 0; c < Math.min(12, after.sheets[sheetId].gridCols); c++) {
        expect(loaded.runtime.snapshot().cell(sheetId, {row: r, col: c})).toEqual(runtime.snapshot().cell(sheetId, {row: r, col: c}));
      }
    } finally {loaded.runtime.dispose();}
  }
  try {await run(runtime, write);} finally {runtime.dispose();}
}
