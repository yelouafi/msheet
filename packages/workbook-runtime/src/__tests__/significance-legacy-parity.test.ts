import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntimeOptions} from "../index";

type Case = [row: number, col: number, input: string, expected: string | number | boolean, canonical?: string, precision?: number];
it("evaluates the next scalar significance and combinatorics batch end to end", async () => {
  await check([
    [0, 0, "=CEILING(2.5,2)", 4], [0, 1, "=FLOOR(2.5,2)", 2], [0, 2, "=MROUND(1.3,0.2)", 1.4, undefined, 2],
    [1, 0, "=CEILING.MATH(-5.5,2,-1)", -6], [1, 1, "=FLOOR.MATH(-5.5,2,-1)", -4], [1, 2, "=CEILING.PRECISE(-4.3,-2)", -4],
    [2, 0, "=FLOOR.PRECISE(-3.2,1)", -4], [2, 1, "=ISO.CEILING(-4.3,2)", -4], [2, 2, "=FACT(5)+FACTDOUBLE(6)", 168],
    [3, 0, "=COMBIN(8,2)", 28], [3, 1, "=COMBINA(4,3)", 20], [3, 2, "=FLOOR(-2.5,2)", -4],
  ]);
});
it("canonicalizes and evaluates localized scalar significance formulas", async () => {
  await check([
    [0, 0, "=PLAFOND(2,5;2)", 4, "=CEILING(2.5,2)"], [0, 1, "=PLANCHER(2,5;2)", 2, "=FLOOR(2.5,2)"],
    [0, 2, "=ARRONDI.AU.MULTIPLE(1,3;0,2)", 1.4, "=MROUND(1.3,0.2)", 2],
    [1, 0, "=PLAFOND.MATH(-5,5;2;-1)", -6, "=CEILING.MATH(-5.5,2,-1)"],
    [1, 1, "=PLANCHER.MATH(-5,5;2;-1)", -4, "=FLOOR.MATH(-5.5,2,-1)"],
    [1, 2, "=PLAFOND.PRECIS(-4,3;-2)", -4, "=CEILING.PRECISE(-4.3,-2)"],
    [2, 0, "=PLANCHER.PRECIS(-3,2;1)", -4, "=FLOOR.PRECISE(-3.2,1)"], [2, 1, "=ISO.PLAFOND(-4,3;2)", -4, "=ISO.CEILING(-4.3,2)"],
    [2, 2, "=FACTDOUBLE(7)", 105], [3, 0, "=COMBIN(8;2)", 28, "=COMBIN(8,2)"], [3, 1, "=COMBINA(4;3)", 20, "=COMBINA(4,3)"],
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
