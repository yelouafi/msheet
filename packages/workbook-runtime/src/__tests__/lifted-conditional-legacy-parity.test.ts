import {expect, it} from "vitest";
import {ErrorType} from "@msheet/core/errors";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

it("spills lifted IFERROR results, ignores unselected fallback errors, and recalculates after edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1.5");
    await write(1, 0, "oops");
    await write(2, 0, "3");
    await write(0, 1, "=NA()");
    await write(1, 1, "200");
    await write(2, 1, "=1/0");
    await write(0, 3, "=IFERROR(VALUE(A1:A3),B1:B3)");

    expect(value(runtime, 0, 3)).toBe(1.5);
    expect(value(runtime, 1, 3)).toBe(200);
    expect(value(runtime, 2, 3)).toBe(3);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    await write(2, 0, "oops");

    expect(value(runtime, 0, 3)).toBe(1.5);
    expect(value(runtime, 1, 3)).toBe(200);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 3})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 2, col: 3})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.DIV0);
  });
});

it("spills lifted IFS results, ignores unselected condition errors, and recalculates after edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1");
    await write(1, 0, "0");
    await write(2, 0, "0");
    await write(0, 1, "10");
    await write(1, 1, "20");
    await write(2, 1, "30");
    await write(0, 2, "=NA()");
    await write(1, 2, "1");
    await write(2, 2, "0");
    await write(0, 3, "100");
    await write(1, 3, "=1/0");
    await write(2, 3, "300");
    await write(0, 4, "1000");
    await write(1, 4, "2000");
    await write(2, 4, "3000");
    await write(0, 6, "=IFS(A1:A3>0,B1:B3,C1:C3>0,D1:D3,TRUE,E1:E3)");

    expect(value(runtime, 0, 6)).toBe(10);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 6})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 1, col: 6})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.DIV0);
    expect(value(runtime, 2, 6)).toBe(3000);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 6})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    await write(2, 2, "2");

    expect(value(runtime, 0, 6)).toBe(10);
    expect((runtime.snapshot().cell(sheetId, {row: 1, col: 6})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.DIV0);
    expect(value(runtime, 2, 6)).toBe(300);
  });
});

it("spills lifted SWITCH results, ignores later case errors, and recalculates after expression edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "a");
    await write(1, 0, "b");
    await write(2, 0, "c");
    await write(3, 0, "d");
    await write(0, 1, "a");
    await write(1, 1, "x");
    await write(2, 1, "z");
    await write(3, 1, "w");
    await write(0, 2, "10");
    await write(1, 2, "20");
    await write(2, 2, "30");
    await write(3, 2, "40");
    await write(0, 3, "=NA()");
    await write(1, 3, "b");
    await write(2, 3, "c");
    await write(3, 3, "q");
    await write(0, 4, "100");
    await write(1, 4, "=1/0");
    await write(2, 4, "300");
    await write(3, 4, "400");
    await write(0, 5, "1000");
    await write(1, 5, "2000");
    await write(2, 5, "3000");
    await write(3, 5, "4000");
    await write(0, 7, "=SWITCH(A1:A4,B1:B4,C1:C4,D1:D4,E1:E4,F1:F4)");

    expect(value(runtime, 0, 7)).toBe(10);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 7})?.value).toMatchObject({kind: "error"});
    expect((runtime.snapshot().cell(sheetId, {row: 1, col: 7})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.DIV0);
    expect(value(runtime, 2, 7)).toBe(300);
    expect(value(runtime, 3, 7)).toBe(4000);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 7})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 4,
    });

    await write(3, 0, "w");

    expect(value(runtime, 0, 7)).toBe(10);
    expect((runtime.snapshot().cell(sheetId, {row: 1, col: 7})?.value as {readonly type: ErrorType}).type).toBe(ErrorType.DIV0);
    expect(value(runtime, 2, 7)).toBe(300);
    expect(value(runtime, 3, 7)).toBe(40);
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
    if (loaded.status !== "loaded") throw new Error("Expected conditional array reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (let r = 0; r < 4; r++) for (let c = 0; c < Math.min(8, after.sheets[sheetId].gridCols); c++) {
        expect(loaded.runtime.snapshot().cell(sheetId, {row: r, col: c})).toEqual(runtime.snapshot().cell(sheetId, {row: r, col: c}));
      }
    } finally {loaded.runtime.dispose();}
  }
  try {await run(runtime, write);} finally {runtime.dispose();}
}
