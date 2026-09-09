import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";

it("spills lifted lookup selector helpers and recalculates after edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "15");
    await write(1, 0, "20");
    await write(2, 0, "35");
    await write(0, 1, "1");
    await write(1, 1, "0");
    await write(2, 1, "1");
    await write(0, 3, "10");
    await write(1, 3, "20");
    await write(2, 3, "30");
    await write(3, 3, "40");
    await write(4, 3, "50");

    await write(4, 0, "bananas");
    await write(5, 0, "bananas");
    await write(4, 1, "0");
    await write(5, 1, "0");
    await write(4, 2, "1");
    await write(5, 2, "-1");
    await write(4, 4, "apples");
    await write(5, 4, "bananas");
    await write(6, 4, "bananas");
    await write(7, 4, "carrots");

    await write(7, 0, "10");
    await write(8, 0, "35");
    await write(9, 0, "40");
    await write(7, 1, "2");
    await write(8, 1, "2");
    await write(9, 1, "1");
    await write(7, 2, "FALSE");
    await write(8, 2, "TRUE");
    await write(9, 2, "FALSE");
    await write(9, 4, "10");
    await write(9, 5, "100");
    await write(10, 4, "20");
    await write(10, 5, "200");
    await write(11, 4, "30");
    await write(11, 5, "300");
    await write(12, 4, "40");
    await write(12, 5, "400");
    await write(13, 4, "50");
    await write(13, 5, "500");

    await write(11, 0, "10");
    await write(12, 0, "35");
    await write(13, 0, "40");
    await write(11, 1, "2");
    await write(12, 1, "2");
    await write(13, 1, "1");
    await write(11, 2, "FALSE");
    await write(12, 2, "TRUE");
    await write(13, 2, "FALSE");
    await write(6, 5, "10");
    await write(6, 6, "20");
    await write(6, 7, "30");
    await write(6, 8, "40");
    await write(6, 9, "50");
    await write(7, 5, "100");
    await write(7, 6, "200");
    await write(7, 7, "300");
    await write(7, 8, "400");
    await write(7, 9, "500");

    await write(15, 0, "1");
    await write(16, 0, "2");
    await write(17, 0, "3");
    await write(15, 1, "1");
    await write(16, 1, "2");
    await write(17, 1, "3");
    await write(15, 2, "1");
    await write(16, 2, "4");
    await write(17, 2, "2");
    await write(15, 3, "TRUE");
    await write(16, 3, "TRUE");
    await write(17, 3, "FALSE");
    await write(15, 4, "Sheet One");
    await write(16, 4, "Sheet2");
    await write(17, 4, "Main");

    await write(0, 6, "=MATCH(A1:A3,D1:D5,B1:B3)");
    await write(4, 7, "=XMATCH(A5:A6,E5:E8,B5:B6,C5:C6)");
    await write(8, 7, "=VLOOKUP(A8:A10,E10:F14,B8:B10,C8:C10)");
    await write(8, 8, "=VLOOKUP(A8:A10,E10:F14,B8:B10)");
    await write(11, 9, "=HLOOKUP(A12:A14,F7:J8,B12:B14,C12:C14)");
    await write(11, 10, "=HLOOKUP(A12:A14,F7:J8,B12:B14)");
    await write(15, 6, "=ADDRESS(A16:A18,B16:B18,C16:C18,D16:D18,E16:E18)");
    await write(15, 7, "=ADDRESS(A16:A18,B16:B18)");

    expect(value(runtime, 0, 6)).toBe(1);
    expect(value(runtime, 1, 6)).toBe(2);
    expect(value(runtime, 2, 6)).toBe(3);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 6})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 3,
    });

    expect(value(runtime, 4, 7)).toBe(2);
    expect(value(runtime, 5, 7)).toBe(3);
    expect(value(runtime, 8, 7)).toBe(100);
    expect(value(runtime, 9, 7)).toBe(300);
    expect(value(runtime, 10, 7)).toBe(40);
    expect(value(runtime, 8, 8)).toBe(100);
    expect(value(runtime, 9, 8)).toBe(300);
    expect(value(runtime, 10, 8)).toBe(40);
    expect(value(runtime, 11, 9)).toBe(100);
    expect(value(runtime, 12, 9)).toBe(300);
    expect(value(runtime, 13, 9)).toBe(40);
    expect(value(runtime, 11, 10)).toBe(100);
    expect(value(runtime, 12, 10)).toBe(300);
    expect(value(runtime, 13, 10)).toBe(40);
    expect(value(runtime, 15, 6)).toBe("'Sheet One'!$A$1");
    expect(value(runtime, 16, 6)).toBe("Sheet2!B2");
    expect(value(runtime, 17, 6)).toBe("Main!R3C[3]");
    expect(value(runtime, 15, 7)).toBe("$A$1");
    expect(value(runtime, 16, 7)).toBe("$B$2");
    expect(value(runtime, 17, 7)).toBe("$C$3");

    await write(2, 0, "42");
    await write(4, 2, "-1");
    await write(9, 1, "2");
    await write(13, 1, "2");
    await write(17, 3, "TRUE");

    expect(value(runtime, 2, 6)).toBe(4);
    expect(value(runtime, 4, 7)).toBe(3);
    expect(value(runtime, 10, 7)).toBe(400);
    expect(value(runtime, 13, 9)).toBe(400);
    expect(value(runtime, 17, 6)).toBe("Main!C$3");
  });
});

it("spills XMATCH results with default search settings and recalculates after edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "bananas");
    await write(1, 0, "carrots");
    await write(0, 3, "apples");
    await write(1, 3, "bananas");
    await write(2, 3, "bananas");
    await write(3, 3, "carrots");
    await write(0, 6, "=XMATCH(A1:A2,D1:D4)");

    expect(value(runtime, 0, 6)).toBe(2);
    expect(value(runtime, 1, 6)).toBe(4);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 6})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 2,
    });

    await write(0, 3, "bananas");

    expect(value(runtime, 0, 6)).toBe(1);
    expect(value(runtime, 1, 6)).toBe(4);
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
    if (loaded.status !== "loaded") throw new Error("Expected lookup array reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (let r = 0; r < 18; r++) for (let c = 0; c < Math.min(11, after.sheets[sheetId].gridCols); c++) {
        expect(loaded.runtime.snapshot().cell(sheetId, {row: r, col: c})).toEqual(runtime.snapshot().cell(sheetId, {row: r, col: c}));
      }
    } finally {loaded.runtime.dispose();}
  }
  try {await run(runtime, write);} finally {runtime.dispose();}
}
