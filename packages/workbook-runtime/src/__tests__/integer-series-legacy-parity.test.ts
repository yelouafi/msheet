import {ErrorType} from "@msheet/core/errors";
import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntimeOptions} from "../index";

type Case = [row: number, col: number, input: string, expected: string | number | boolean | {type: ErrorType}, canonical?: string, precision?: number];
it("evaluates the next scalar integer and series batch end to end", async () => {
  await check([
    [0, 0, "1", 1], [1, 0, "-0.5", -0.5], [2, 0, "0.041666666666666664", 0.041666666666666664], [3, 0, "-0.001388888888888889", -0.001388888888888889],
    [0, 1, "2", 2], [1, 1, "skip", "skip"], [2, 1, "TRUE", true], [3, 1, "=NA()", {type: ErrorType.NA}],
    [0, 2, "=GCD(24,36,54)", 6], [1, 2, "=LCM(5,6,15)", 30], [2, 2, "=MULTINOMIAL(2,3,4)", 1260],
    [3, 2, "=SERIESSUM(PI()/4,0,2,A1:A4)", 0.7071032148228457, undefined, 2],
    [4, 2, '=SUMSQ(3,"4",B1:B4)', 29],
    [5, 2, "=SERIESSUM(PI()/4,0,2,{1,-0.5,0.041666666666666664,-0.001388888888888889})", 0.7071032148228457, undefined, 2],
  ]);
});
it("canonicalizes and evaluates localized scalar integer and series formulas", async () => {
  await check([
    [0, 0, "1", 1], [1, 0, "-0,5", -0.5], [2, 0, "0,041666666666666664", 0.041666666666666664], [3, 0, "-0,001388888888888889", -0.001388888888888889],
    [0, 1, "2", 2], [1, 1, "skip", "skip"], [2, 1, "VRAI", true], [3, 1, "=NA()", {type: ErrorType.NA}],
    [0, 2, "=PGCD(24;36;54)", 6, "=GCD(24,36,54)"], [1, 2, "=PPCM(5;6;15)", 30, "=LCM(5,6,15)"],
    [2, 2, "=MULTINOMIALE(2;3;4)", 1260, "=MULTINOMIAL(2,3,4)"],
    [3, 2, "=SOMME.SERIES(PI()/4;0;2;A1:A4)", 0.7071032148228457, "=SERIESSUM(PI()/4,0,2,A1:A4)", 2],
    [4, 2, '=SOMME.CARRES(3;"4";B1:B4)', 29, '=SUMSQ(3,"4",B1:B4)'],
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
