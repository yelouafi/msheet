import {expect, it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

it("spills lifted TEXT, DOLLAR, and FIXED results and recalculates after edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1234.567");
    await write(1, 0, "-89.5");
    await write(2, 0, "oops");
    await write(0, 1, '="0.0"');
    await write(1, 1, '="0.00"');
    await write(2, 1, '="0"');
    await write(0, 2, "1");
    await write(1, 2, "0");
    await write(2, 2, "2");
    await write(0, 3, "FALSE");
    await write(1, 3, "TRUE");
    await write(2, 3, "FALSE");
    await write(0, 5, "=TEXT(A1:A3,B1:B3)");
    await write(0, 6, "=DOLLAR(A1:A3,C1:C3)");
    await write(0, 7, "=FIXED(A1:A3,C1:C3,D1:D3)");

    expect(value(runtime, 0, 5)).toBe("1234.6");
    expect(value(runtime, 1, 5)).toBe("-89.50");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 5})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 5})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.VALUE);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 5})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    expect(value(runtime, 0, 6)).toBe("$1,234.6");
    expect(value(runtime, 1, 6)).toBe("($90)");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 6})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 6})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.VALUE);

    expect(value(runtime, 0, 7)).toBe("1,234.6");
    expect(value(runtime, 1, 7)).toBe("-90");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 7})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 7})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.VALUE);

    await write(2, 0, "45.678");
    await write(0, 3, "TRUE");

    expect(value(runtime, 2, 5)).toBe("46");
    expect(value(runtime, 2, 6)).toBe("$45.68");
    expect(value(runtime, 0, 7)).toBe("1234.6");
    expect(value(runtime, 2, 7)).toBe("45.68");
  });
});

it("spills lifted FIXED results with omitted defaults and recalculates after edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1234.567");
    await write(1, 0, "-89.5");
    await write(2, 0, "oops");
    await write(0, 5, "=FIXED(A1:A3)");

    expect(value(runtime, 0, 5)).toBe("1,234.57");
    expect(value(runtime, 1, 5)).toBe("-89.50");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 5})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 5})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.VALUE);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 5})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    await write(2, 0, "45.678");

    expect(value(runtime, 2, 5)).toBe("45.68");
  });
});

it("spills lifted IF results, ignores unselected branch errors, and recalculates after condition edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1");
    await write(1, 0, "0");
    await write(2, 0, "2");
    await write(0, 1, "10");
    await write(1, 1, "20");
    await write(2, 1, "30");
    await write(0, 2, "=NA()");
    await write(1, 2, "200");
    await write(2, 2, "=1/0");
    await write(0, 3, "=IF(A1:A3>0,B1:B3,C1:C3)");

    expect(value(runtime, 0, 3)).toBe(10);
    expect(value(runtime, 1, 3)).toBe(200);
    expect(value(runtime, 2, 3)).toBe(30);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    await write(1, 0, "2");

    expect(value(runtime, 0, 3)).toBe(10);
    expect(value(runtime, 1, 3)).toBe(20);
    expect(value(runtime, 2, 3)).toBe(30);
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
    if (loaded.status !== "loaded") throw new Error("Expected formatted text/IF reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (let r = 0; r < 3; r++) for (let c = 0; c < Math.min(8, after.sheets[sheetId].gridCols); c++) {
        expect(loaded.runtime.snapshot().cell(sheetId, {row: r, col: c})).toEqual(runtime.snapshot().cell(sheetId, {row: r, col: c}));
      }
    } finally {loaded.runtime.dispose();}
  }
  try {await run(runtime, write);} finally {runtime.dispose();}
}
