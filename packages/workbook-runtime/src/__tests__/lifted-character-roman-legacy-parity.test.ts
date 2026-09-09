import {expect, it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

it("spills lifted CHAR, CODE, and T results with per-cell validation and recalculation", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "65");
    await write(1, 0, "66");
    await write(2, 0, "0");
    await write(3, 0, "67");
    await write(0, 1, "Alpha");
    await write(1, 1, "");
    await write(2, 1, "=1/0");
    await write(3, 1, "beta");
    await write(0, 2, "hello");
    await write(1, 2, "42");
    await write(2, 2, "TRUE");
    await write(3, 2, "=NA()");
    await write(0, 4, "=CHAR(A1:A4)");
    await write(0, 5, "=CODE(B1:B4)");
    await write(0, 6, "=T(C1:C4)");

    expect(value(runtime, 0, 4)).toBe("A");
    expect(value(runtime, 1, 4)).toBe("B");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 4})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 4})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.VALUE);
    expect(value(runtime, 3, 4)).toBe("C");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    expect(value(runtime, 0, 5)).toBe(65);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 5})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 1, col: 5})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.VALUE);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 5})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 5})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.DIV0);
    expect(value(runtime, 3, 5)).toBe(98);

    expect(value(runtime, 0, 6)).toBe("hello");
    expect(value(runtime, 1, 6)).toBe("");
    expect(value(runtime, 2, 6)).toBe("");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 6})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 3, col: 6})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.NA);

    await write(2, 0, "68");
    await write(1, 1, "!");
    await write(1, 2, "world");

    expect(value(runtime, 2, 4)).toBe("D");
    expect(value(runtime, 1, 5)).toBe(33);
    expect(value(runtime, 1, 6)).toBe("world");
  });
});

it("spills lifted ROMAN and ARABIC results with per-cell validation and recalculation", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "499");
    await write(1, 0, "499");
    await write(2, 0, "499");
    await write(3, 0, "9");
    await write(0, 1, "0");
    await write(1, 1, "4");
    await write(2, 1, "5");
    await write(3, 1, "TRUE");
    await write(0, 2, "mxmvii");
    await write(1, 2, "ID");
    await write(2, 2, "oops");
    await write(3, 2, "-MMXI");
    await write(0, 4, "=ROMAN(A1:A4,B1:B4)");
    await write(0, 5, "=ARABIC(C1:C4)");

    expect(value(runtime, 0, 4)).toBe("CDXCIX");
    expect(value(runtime, 1, 4)).toBe("ID");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 4})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 4})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.VALUE);
    expect(value(runtime, 3, 4)).toBe("IX");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    expect(value(runtime, 0, 5)).toBe(1997);
    expect(value(runtime, 1, 5)).toBe(499);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 5})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 5})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.VALUE);
    expect(value(runtime, 3, 5)).toBe(-2011);

    await write(2, 1, "1");
    await write(2, 2, "X");

    expect(value(runtime, 2, 4)).toBe("LDVLIV");
    expect(value(runtime, 2, 5)).toBe(10);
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
    if (loaded.status !== "loaded") throw new Error("Expected character/Roman reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (let r = 0; r < 4; r++) for (let c = 0; c < Math.min(7, after.sheets[sheetId].gridCols); c++) {
        expect(loaded.runtime.snapshot().cell(sheetId, {row: r, col: c})).toEqual(runtime.snapshot().cell(sheetId, {row: r, col: c}));
      }
    } finally {loaded.runtime.dispose();}
  }
  try {await run(runtime, write);} finally {runtime.dispose();}
}
