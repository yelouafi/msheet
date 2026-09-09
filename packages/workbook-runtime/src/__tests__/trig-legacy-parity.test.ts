import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntimeOptions} from "../index";

type Case = [row: number, col: number, input: string, expected: string | number | boolean, canonical?: string, precision?: number];
it("evaluates the next scalar trig batch end to end", async () => {
  await check([
    [0, 0, "=COS(PI())", -1, undefined, 2], [0, 1, "=SIN(PI()/2)", 1, undefined, 2], [0, 2, "=TAN(PI()/4)", 1, undefined, 2],
    [1, 0, "=ACOS(-0.5)", 2 * Math.PI / 3, undefined, 2], [1, 1, "=ASIN(0.5)", Math.PI / 6, undefined, 2], [1, 2, "=ATAN2(-1,-1)", -3 * Math.PI / 4, undefined, 2],
    [2, 0, "=COSH(4)", Math.cosh(4), undefined, 2], [2, 1, "=SINH(-2)", Math.sinh(-2), undefined, 2], [2, 2, "=TANH(0.5)", Math.tanh(0.5), undefined, 2],
    [3, 0, "=ACOSH(2)", Math.acosh(2), undefined, 2], [3, 1, "=ASINH(-2)", Math.asinh(-2), undefined, 2], [3, 2, "=ATANH(0.5)", Math.atanh(0.5), undefined, 2],
  ]);
});
it("canonicalizes and evaluates localized scalar trig formulas", async () => {
  await check([
    [0, 0, "=COS(PI())", -1, "=COS(PI())", 2], [0, 1, "=SIN(PI()/2)", 1, "=SIN(PI()/2)", 2],
    [0, 2, "=ATAN2(-1;-1)", -3 * Math.PI / 4, "=ATAN2(-1,-1)", 2],
    [1, 0, "=TANH(0,5)", Math.tanh(0.5), "=TANH(0.5)", 2], [1, 1, "=ACOSH(2)", Math.acosh(2), "=ACOSH(2)", 2],
    [1, 2, "=ATANH(0,5)", Math.atanh(0.5), "=ATANH(0.5)", 2],
  ], {locale: "fr-FR"});
});

async function check(cases: Case[], settings?: WorkbookRuntimeOptions["settings"]) {
  const sheetId = "sheet-1", runtime = createWorkbookRuntime({rows: 20, cols: 10, settings, formulaFunctionPacks: fullPreset}, () => {});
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
      } else expect(cell?.value).toBe(expected);
    }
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
