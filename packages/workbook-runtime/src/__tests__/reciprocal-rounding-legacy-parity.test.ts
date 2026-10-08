import {ErrorType} from "@msheet/core/errors";
import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntimeOptions} from "../index";

type Case = [row: number, col: number, input: string, expected: string | number | boolean | {type: ErrorType}, canonical?: string, precision?: number];
it("evaluates the next scalar reciprocal trig batch end to end", async () => {
  await check([
    [0, 0, "=ACOT(2)", Math.atan2(1, 2), undefined, 2], [0, 1, "=COT(PI()/4)", 1, undefined, 2], [0, 2, "=CSC(PI()/2)", 1, undefined, 2],
    [1, 0, "=SEC(PI()/3)", 2, undefined, 2], [1, 1, "=ACOTH(2)", Math.atanh(0.5), undefined, 2], [1, 2, "=COTH(2)", 1 / Math.tanh(2), undefined, 2],
    [2, 0, "=CSCH(1.5)", 1 / Math.sinh(1.5), undefined, 2], [2, 1, "=SECH(1.5)", 1 / Math.cosh(1.5), undefined, 2], [2, 2, "=SQRTPI(9)", Math.sqrt(9 * Math.PI), undefined, 2],
    [3, 0, "=COTH(134217728)", {type: ErrorType.NUM}], [3, 1, "=CSCH(134217728)", {type: ErrorType.NUM}], [3, 2, "=SECH(134217728)", {type: ErrorType.NUM}],
  ]);
});
it("canonicalizes and evaluates localized scalar reciprocal trig formulas", async () => {
  await check([
    [0, 0, "=ACOT(2)", Math.atan2(1, 2), "=ACOT(2)", 2], [0, 1, "=COT(PI()/4)", 1, "=COT(PI()/4)", 2], [0, 2, "=SEC(PI()/3)", 2, "=SEC(PI()/3)", 2],
    [1, 0, "=ACOTH(2)", Math.atanh(0.5), "=ACOTH(2)", 2], [1, 1, "=COTH(0,5)", 1 / Math.tanh(0.5), "=COTH(0.5)", 2], [1, 2, "=CSCH(1,5)", 1 / Math.sinh(1.5), "=CSCH(1.5)", 2],
    [2, 0, "=SECH(1,5)", 1 / Math.cosh(1.5), "=SECH(1.5)", 2], [2, 1, "=SQRTPI(9)", Math.sqrt(9 * Math.PI), "=SQRTPI(9)", 2],
  ], {locale: "fr-FR"});
});
it("evaluates the next scalar rounding/parity batch end to end", async () => {
  await check([
    [0, 0, "=ROUNDUP(3.14159,3)", 3.142], [0, 1, "=ROUNDDOWN(-3.14159,1)", -3.1], [0, 2, "=TRUNC(31415.92654,-2)", 31400],
    [1, 0, "=QUOTIENT(-10,3)", -3], [1, 1, "=EVEN(1.5)+ODD(-2)", -1], [1, 2, "=ISEVEN(2.5)", true], [2, 0, "=ISODD(-1)", true],
  ]);
});
it("canonicalizes and evaluates localized scalar rounding/parity formulas", async () => {
  await check([
    [0, 0, "=ARRONDI.SUP(3,14159;3)", 3.142, "=ROUNDUP(3.14159,3)"],
    [0, 1, "=ARRONDI.INF(-3,14159;1)", -3.1, "=ROUNDDOWN(-3.14159,1)"],
    [0, 2, "=TRONQUE(31415,92654;-2)", 31400, "=TRUNC(31415.92654,-2)"],
    [1, 0, "=PAIR(1,5)", 2, "=EVEN(1.5)"], [1, 1, "=IMPAIR(-2)", -3, "=ODD(-2)"],
    [1, 2, "=EST.PAIR(2,5)", true, "=ISEVEN(2.5)"], [2, 0, "=EST.IMPAIR(-1)", true, "=ISODD(-1)"],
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
      } else if (typeof expected === "object") expect(cell?.value).toMatchObject({kind: "error", type: expected.type});
      else expect(cell?.value).toBe(expected);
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
