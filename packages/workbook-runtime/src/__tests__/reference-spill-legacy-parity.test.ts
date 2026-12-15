import {ErrorType} from "@msheet/core/errors";
import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime} from "../index";

type Case = [row: number, col: number, input: string, expected: string | number | boolean | {type: ErrorType}, canonical?: string, precision?: number];
it("matches the promoted conformity edge cases end to end", async () => {
  await check([
    // Excel 16.114.1 loc20: blank fallback inside formulas, zero as the cell result.
    [0, 0, "42", 42], [0, 1, '=INDIRECT("R1C1",FALSE)', 42], [0, 2, "=IFERROR(1/0,A2)", 0],
    [0, 3, "=TIME(32768,0,0)", {type: ErrorType.NUM}], [0, 4, '=ISEVEN("2")', {type: ErrorType.VALUE}],
    [0, 5, "=ISEVEN(TRUE)", {type: ErrorType.VALUE}], [0, 6, '=ISODD("3")', {type: ErrorType.VALUE}],
    [0, 7, "=POWER(-1,0.5)", {type: ErrorType.NUM}], [0, 8, "=POWER(10,400)", {type: ErrorType.NUM}],
    [2, 1, '=TEXTSPLIT("A-b","a","|",0,1)', ""],
  ], snapshot => {
    const anchor = snapshot.cell("sheet-1", {row: 2, col: 1});
    if (!anchor) return;
    expect(anchor.spill).toEqual({kind: "anchor", width: 2, height: 1});
    expect(snapshot.cell("sheet-1", {row: 2, col: 2})).toMatchObject({value: "-b", spill: {kind: "child", anchor: {row: 2, col: 1}}});
  });
});
it("supports reference-return CHOOSE/INDEX flows and nested subtotal handling end to end", async () => {
  await check([
    [0, 0, "1", 1], [1, 0, "2", 2], [2, 0, "3", 3], [0, 1, "10", 10], [1, 1, "20", 20], [2, 1, "30", 30],
    [3, 0, "=SUBTOTAL(9,A1:A3)", 6], [0, 3, "=SUM(CHOOSE(2,A1:A3,B1:B3))", 60],
    [1, 3, "=SUM(INDEX(A1:B3,0,2))", 60], [2, 3, "=SUM(INDEX(A1:B3,2))", 22],
    [3, 3, "=SUBTOTAL(9,A1:A4)", 6], [4, 3, "=AGGREGATE(9,0,A1:A4)", 6], [5, 3, "=AGGREGATE(9,4,A1:A4)", 12],
  ]);
});
it("spills whole-column INDEX results from the formula anchor", async () => {
  await check([
    [0, 0, "1", 1], [1, 0, "2", 2], [2, 0, "3", 3], [0, 1, "10", 10], [1, 1, "20", 20], [2, 1, "30", 30],
    [0, 3, "=INDEX(A1:B3,0,2)", 10],
  ], snapshot => {
    const anchor = snapshot.cell("sheet-1", {row: 0, col: 3});
    if (!anchor) return;
    expect(anchor.spill).toEqual({kind: "anchor", width: 1, height: 3});
    expect(snapshot.cell("sheet-1", {row: 1, col: 3})).toMatchObject({value: {kind: "number", value: 20}, spill: {kind: "child", anchor: {row: 0, col: 3}}});
    expect(snapshot.cell("sheet-1", {row: 2, col: 3})).toMatchObject({value: {kind: "number", value: 30}, spill: {kind: "child", anchor: {row: 0, col: 3}}});
  });
});

async function check(cases: Case[], verifySpill?: (snapshot: ReturnType<WorkbookRuntime["snapshot"]>) => void) {
  const sheetId = "sheet-1", runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: fullPreset}, () => {});
  const verify = (snapshot: ReturnType<typeof runtime.snapshot>, count: number) => {
    for (const [row, col, input, expected, canonical, precision] of cases.slice(0, count)) {
      const cell = snapshot.cell(sheetId, {row, col});
      expect(cell?.input).toBe(canonical ?? input);
      if (typeof expected === "number") {
        expect(cell?.value).toMatchObject({kind: "number"});
        const value = cell?.value;
        if (!value || typeof value !== "object" || value.kind !== "number") throw new Error("Expected numeric result");
        if (precision === undefined) expect(value.value).toBe(expected);
        else expect(value.value).toBeCloseTo(expected, precision);
      } else if (typeof expected === "object") expect(cell?.value).toMatchObject({kind: "error", type: expected.type});
      else expect(cell?.value).toBe(expected);
    }
    verifySpill?.(snapshot);
  };
  try {
    for (const [index, [row, col, input]] of cases.entries()) {
      const before = runtime.snapshot().document();
      const result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row, col, input}]});
      expect(result.status).toBe("committed");
      if (result.status !== "committed") throw new Error("Expected formula write");
      verify(runtime.snapshot(), index + 1);
      const after = runtime.snapshot().document();
      await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
      await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
      verify(runtime.snapshot(), index + 1);
      const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks: fullPreset}, () => {});
      expect(loaded.status).toBe("loaded");
      if (loaded.status !== "loaded") throw new Error("Expected formula reload");
      try {expect(loaded.runtime.snapshot().document()).toEqual(after); verify(loaded.runtime.snapshot(), index + 1);}
      finally {loaded.runtime.dispose();}
    }
  } finally {runtime.dispose();}
}
