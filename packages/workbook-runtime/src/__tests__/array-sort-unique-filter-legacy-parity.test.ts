import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";
import {ErrorType} from "@msheet/core/errors";
const sheetId = "sheet-1";

it("preserves mixed-type SORTBY ordering across numbers, text, booleans, and errors", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "num");
    await write(0, 1, "2");
    await write(1, 0, "text-b");
    await write(1, 1, "b");
    await write(2, 0, "text-a");
    await write(2, 1, "A");
    await write(3, 0, "bool-false");
    await write(3, 1, "FALSE");
    await write(4, 0, "bool-true");
    await write(4, 1, "TRUE");
    await write(5, 0, "div0");
    await write(5, 1, "=1/0");
    await write(6, 0, "na");
    await write(6, 1, "=NA()");

    await write(0, 4, "=SORTBY(A1:B7,B1:B7,1)");

    expect(value(runtime, 0, 4)).toBe("num");
    expect(value(runtime, 1, 4)).toBe("text-a");
    expect(value(runtime, 2, 4)).toBe("text-b");
    expect(value(runtime, 3, 4)).toBe("bool-false");
    expect(value(runtime, 4, 4)).toBe("bool-true");
    expect(value(runtime, 5, 4)).toBe("div0");
    expect(value(runtime, 6, 4)).toBe("na");

    const div0Value = runtime.snapshot().cell(sheetId, {row: 5, col: 5})?.value;
    expect(div0Value).toMatchObject({kind: "error"});
    expect((div0Value as {readonly type: ErrorType}).type).toBe(ErrorType.DIV0);

    const naValue = runtime.snapshot().cell(sheetId, {row: 6, col: 5})?.value;
    expect(naValue).toMatchObject({kind: "error"});
    expect((naValue as {readonly type: ErrorType}).type).toBe(ErrorType.NA);
  });
});

it("spills UNIQUE results from the formula anchor", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "1");
    await write(0, 1, "red");
    await write(1, 0, "2");
    await write(1, 1, "blue");
    await write(2, 0, "1");
    await write(2, 1, "red");
    await write(3, 0, "3");
    await write(3, 1, "blue");

    await write(0, 4, "=UNIQUE(A1:B4)");

    expect(value(runtime, 0, 4)).toBe(1);
    expect(value(runtime, 0, 5)).toBe("red");
    expect(value(runtime, 1, 4)).toBe(2);
    expect(value(runtime, 1, 5)).toBe("blue");
    expect(value(runtime, 2, 4)).toBe(3);
    expect(value(runtime, 2, 5)).toBe("blue");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 3,
    });
  });
});

it("spills UNIQUE exactly-once results with case-insensitive text dedupe", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "red");
    await write(1, 0, "RED");
    await write(2, 0, "blue");
    await write(3, 0, "TRUE");
    await write(4, 0, "FALSE");
    await write(5, 0, "TRUE");

    await write(0, 4, "=UNIQUE(A1:A6,,TRUE)");

    expect(value(runtime, 0, 4)).toBe("blue");
    expect(value(runtime, 1, 4)).toBe(false);
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 4})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 1,
      height: 2,
    });
  });
});

it("spills FILTER results from the formula anchor", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "x");
    await write(0, 1, "10");
    await write(1, 0, "y");
    await write(1, 1, "20");
    await write(2, 0, "x");
    await write(2, 1, "30");
    await write(3, 0, "x");
    await write(3, 1, "40");

    await write(0, 4, '=FILTER(A1:B4,A1:A4="x")');

    expect(value(runtime, 0, 4)).toBe("x");
    expect(value(runtime, 0, 5)).toBe(10);
    expect(value(runtime, 1, 4)).toBe("x");
    expect(value(runtime, 1, 5)).toBe(30);
    expect(value(runtime, 2, 4)).toBe("x");
    expect(value(runtime, 2, 5)).toBe(40);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 3,
    });
  });
});

it("spills FILTER results for lifted SEARCH predicates and recalculates fallback states", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "apple pie");
    await write(0, 1, "101");
    await write(0, 2, "apple");
    await write(1, 0, "berry tart");
    await write(1, 1, "202");
    await write(1, 2, "berry");
    await write(2, 0, "apricot jam");
    await write(2, 1, "303");
    await write(2, 2, "apricot");
    await write(3, 0, "melon bowl");
    await write(3, 1, "404");
    await write(3, 2, "melon");
    await write(0, 4, "ap");

    await write(0,
      6,
      '=FILTER(B1:C4,ISNUMBER(SEARCH(E1,A1:A4)),"No Match")',
    );

    expect(value(runtime, 0, 6)).toBe(101);
    expect(value(runtime, 0, 7)).toBe("apple");
    expect(value(runtime, 1, 6)).toBe(303);
    expect(value(runtime, 1, 7)).toBe("apricot");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 6})?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 2,
    });
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 7})?.spill).toEqual({
      kind: "child",
      anchor: { row: 0, col: 6 },
    });

    await write(0, 4, "berry");

    expect(value(runtime, 0, 6)).toBe(202);
    expect(value(runtime, 0, 7)).toBe("berry");
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 6})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 7})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 6})?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 1,
    });

    await write(0, 4, "zzz");

    expect(value(runtime, 0, 6)).toBe("No Match");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 7})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 6})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 7})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 6})?.spill).toBeUndefined();
  });
});

it("spills FILTER results for lifted arithmetic criteria masks", async () => {
  await scenario(async (runtime, write) => {
    await write(0, 0, "x");
    await write(1, 0, "y");
    await write(2, 0, "x");
    await write(3, 0, "x");
    await write(0, 1, "10");
    await write(1, 1, "20");
    await write(2, 1, "30");
    await write(3, 1, "40");
    await write(0, 4, '=FILTER(A1:B4,(A1:A4="x")*(B1:B4>10),"No Match")');

    expect(value(runtime, 0, 4)).toBe("x");
    expect(value(runtime, 0, 5)).toBe(30);
    expect(value(runtime, 1, 4)).toBe("x");
    expect(value(runtime, 1, 5)).toBe(40);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 2,
    });

    await write(3, 1, "5");

    expect(value(runtime, 0, 4)).toBe("x");
    expect(value(runtime, 0, 5)).toBe(30);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 4})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 5})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 4})?.spill).toEqual({
      kind: "anchor",
      width: 2,
      height: 1,
    });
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
    if (loaded.status !== "loaded") throw new Error("Expected sort/unique/filter array reload");
    try {
      expect(loaded.runtime.snapshot().document()).toEqual(after);
      for (let r = 0; r < 7; r++) for (let c = 0; c < Math.min(8, after.sheets[sheetId].gridCols); c++) {
        expect(loaded.runtime.snapshot().cell(sheetId, {row: r, col: c})).toEqual(runtime.snapshot().cell(sheetId, {row: r, col: c}));
      }
    } finally {loaded.runtime.dispose();}
  }
  try {await run(runtime, write);} finally {runtime.dispose();}
}
