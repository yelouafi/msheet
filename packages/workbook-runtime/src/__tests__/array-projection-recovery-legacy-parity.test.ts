import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
import {ErrorType} from "@msheet/core/errors";
const sheetId = "sheet-1";

it("spills column-axis FILTER, SORT, SORTBY, and UNIQUE results and recalculates projection edits", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "10");
    await write(0, 1, "20");
    await write(0, 2, "30");
    await write(0, 3, "40");
    await write(1, 0, "a");
    await write(1, 1, "b");
    await write(1, 2, "c");
    await write(1, 3, "d");
    await write(2, 0, "TRUE");
    await write(2, 1, "FALSE");
    await write(2, 2, "TRUE");
    await write(2, 3, "FALSE");

    await write(4, 0, "3");
    await write(4, 1, "1");
    await write(4, 2, "2");
    await write(4, 3, "4");
    await write(5, 0, "c");
    await write(5, 1, "a");
    await write(5, 2, "b");
    await write(5, 3, "d");

    await write(7, 0, "9");
    await write(7, 1, "7");
    await write(7, 2, "8");
    await write(7, 3, "6");
    await write(8, 0, "w");
    await write(8, 1, "x");
    await write(8, 2, "y");
    await write(8, 3, "z");
    await write(10, 0, "2");
    await write(10, 1, "4");
    await write(10, 2, "1");
    await write(10, 3, "3");

    await write(12, 0, "x");
    await write(12, 1, "x");
    await write(12, 2, "y");
    await write(12, 3, "z");
    await write(13, 0, "1");
    await write(13, 1, "1");
    await write(13, 2, "2");
    await write(13, 3, "3");

    await write(0, 6, "=FILTER(A1:D2,A3:D3)");
    await write(4, 6, "=SORT(A5:D6,2,1,TRUE)");
    await write(7, 6, "=SORTBY(A8:D9,A11:D11,-1)");
    await write(12, 6, "=UNIQUE(A13:D14,TRUE)");

    expect(value(runtime, 0, 6)).toBe(10);
    expect(value(runtime, 0, 7)).toBe(30);
    expect(value(runtime, 1, 6)).toBe("a");
    expect(value(runtime, 1, 7)).toBe("c");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 6})?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 2,
    });

    expect(value(runtime, 4, 6)).toBe(1);
    expect(value(runtime, 4, 9)).toBe(4);
    expect(value(runtime, 5, 6)).toBe("a");
    expect(value(runtime, 5, 9)).toBe("d");
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 6})?.spill).toEqual({
      kind: "anchor",
      width: 4,
      height: 2,
    });

    expect(value(runtime, 7, 6)).toBe(7);
    expect(value(runtime, 7, 9)).toBe(8);
    expect(value(runtime, 8, 6)).toBe("x");
    expect(value(runtime, 8, 9)).toBe("y");
    expect(runtime.snapshot().cell(sheetId, {row: 7, col: 6})?.spill).toEqual({
      kind: "anchor",
      width: 4,
      height: 2,
    });

    expect(value(runtime, 12, 6)).toBe("x");
    expect(value(runtime, 12, 8)).toBe("z");
    expect(value(runtime, 13, 6)).toBe(1);
    expect(value(runtime, 13, 8)).toBe(3);
    expect(runtime.snapshot().cell(sheetId, {row: 12, col: 6})?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });

    await write(2, 1, "TRUE");
    await write(10, 1, "0");
    await write(12, 3, "y");
    await write(13, 3, "2");

    expect(value(runtime, 0, 6)).toBe(10);
    expect(value(runtime, 0, 7)).toBe(20);
    expect(value(runtime, 0, 8)).toBe(30);
    expect(value(runtime, 1, 6)).toBe("a");
    expect(value(runtime, 1, 7)).toBe("b");
    expect(value(runtime, 1, 8)).toBe("c");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 6})?.spill).toEqual({
      kind: "anchor",
      width: 3,
      height: 2,
    });

    expect(value(runtime, 7, 6)).toBe(6);
    expect(value(runtime, 7, 7)).toBe(9);
    expect(value(runtime, 7, 8)).toBe(8);
    expect(value(runtime, 7, 9)).toBe(7);
    expect(value(runtime, 8, 6)).toBe("z");
    expect(value(runtime, 8, 7)).toBe("w");
    expect(value(runtime, 8, 8)).toBe("y");
    expect(value(runtime, 8, 9)).toBe("x");

    expect(value(runtime, 12, 6)).toBe("x");
    expect(value(runtime, 12, 7)).toBe("y");
    expect(value(runtime, 13, 6)).toBe(1);
    expect(value(runtime, 13, 7)).toBe(2);
    expect(runtime.snapshot().cell(sheetId, {row: 12, col: 8})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 13, col: 8})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 12, col: 6})?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 2,
    });
  });
});

it("spills LINEST coefficients, blocks on a populated footprint, and re-spills after recalc", async () => {
  await scenario(async (runtime, write, clear) => {
    // Training data for y = 2x at x = 1..4.
    await write(0, 0, "2");
    await write(1, 0, "4");
    await write(2, 0, "6");
    await write(3, 0, "8");
    await write(0, 1, "1");
    await write(1, 1, "2");
    await write(2, 1, "3");
    await write(3, 1, "4");

    // Block the spill footprint at (0,4) (LINEST spills 1x2 so (0,4) is the blocked child).
    await write(0, 4, "blocker");
    await write(0, 3, "=LINEST(A1:A4,B1:B4)");

    const blocked = runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.value;
    expect(blocked).toMatchObject({kind: "error"});
    expect((blocked as {readonly type: ErrorType}).type).toBe(ErrorType.SPILL);
    expect(value(runtime, 0, 4)).toBe("blocker");

    // Clear the blocker — spill should now succeed with slope=2, intercept=0.
    await clear(0, 4);

    expect(value(runtime, 0, 3)).toBe(2);
    expect(value(runtime, 0, 4)).toBe(0);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 3})?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 1,
    });
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "child",
      anchor: { row: 0, col: 3 },
    });

    // Edit the underlying y-values to y = 3x + 1; spilled coefficients should recalc.
    await write(0, 0, "4");
    await write(1, 0, "7");
    await write(2, 0, "10");
    await write(3, 0, "13");

    expect(value(runtime, 0, 3)).toBe(3);
    expect(value(runtime, 0, 4)).toBe(1);
  });
});

it("detects circular references", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "=B1");
    await write(0, 1, "=A1");

    expect(value(runtime, 0, 0)).toMatchObject({kind: "error"});
  });
});

it("recovers when a parse-error formula is corrected", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "=SUM(");

    let value = runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value;
    expect(value).toMatchObject({kind: "error"});
    expect((value as {readonly type: ErrorType}).type).toBe(ErrorType.NAME);

    await write(0, 0, "=SUM(1,2)");

    value = runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value;
    expect(unwrapCellValue(value ?? null)).toBe(3);
  });
});
function value(runtime: WorkbookRuntime, row: number, col: number) {
  const value = runtime.snapshot().cell(sheetId, {row, col})?.value;
  return value && typeof value === "object" && value.kind === "number" ? value.value : value;
}
async function scenario(run: (runtime: WorkbookRuntime, write: (row: number, col: number, input: string) => Promise<void>, clear: (row: number, col: number) => Promise<void>) => Promise<void>) {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: fullPreset}, () => {});
  async function commit(command: WorkbookCommand) {
    const before = runtime.snapshot(), result = await runtime.execute(command);
    expect(["committed", "unchanged"]).toContain(result.status);
    const after = runtime.snapshot().document();
    if (result.status === "committed") {
      await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
      await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    } else expect(runtime.snapshot()).toBe(before);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks: fullPreset}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw new Error("Expected projection/recovery reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (let r = 0; r < 14; r++) for (let c = 0; c < Math.min(10, after.sheets[sheetId].gridCols); c++) {
        expect(loaded.runtime.snapshot().cell(sheetId, {row: r, col: c})).toEqual(runtime.snapshot().cell(sheetId, {row: r, col: c}));
      }
    } finally {loaded.runtime.dispose();}
  }
  const write = (row: number, col: number, input: string) => commit({kind: "cells.write", sheetId, writes: [{row, col, input}]});
  const clear = (row: number, col: number) => commit({kind: "cells.clearContent", sheetId, ranges: [{start: {row, col}, end: {row, col}}]});
  try {await run(runtime, write, clear);} finally {runtime.dispose();}
}

function unwrapCellValue(value: unknown) {
  return value && typeof value === "object" && "kind" in value && value.kind === "number" && "value" in value ? value.value : value;
}
