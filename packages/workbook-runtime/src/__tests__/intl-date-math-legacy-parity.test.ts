import {expect, it} from "vitest";
import {buildDateSerial} from "@msheet/core/temporal";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntimeOptions} from "../index";

type Case = [row: number, col: number, input: string, expected: string | number | boolean, canonical?: string, precision?: number];
it("evaluates the next scalar date intl batch end to end", async () => {
  await check([
    [0, 1, "=DATE(2024,1,3)", buildDateSerial(2024, 1, 3)], [1, 1, "=DATE(2024,1,8)", buildDateSerial(2024, 1, 8)],
    [0, 2, "=DAYS360(DATE(2011,1,1),DATE(2011,12,31))", 360],
    [1, 2, "=WORKDAY.INTL(DATE(2024,1,1),5,11,B1:B2)", buildDateSerial(2024, 1, 9)],
    [2, 2, '=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,10),"0000011",B1:B2)', 6],
    [3, 2, "=EPOCHTODATE(0,2)", buildDateSerial(1970, 1, 1)],
  ]);
});
it("canonicalizes and evaluates localized scalar date intl formulas", async () => {
  await check([
    [0, 1, "=DATE(2024;1;3)", buildDateSerial(2024, 1, 3), "=DATE(2024,1,3)"],
    [1, 1, "=DATE(2024;1;8)", buildDateSerial(2024, 1, 8), "=DATE(2024,1,8)"],
    [0, 2, "=JOURS360(DATE(2011;1;1);DATE(2011;12;31))", 360, "=DAYS360(DATE(2011,1,1),DATE(2011,12,31))"],
    [1, 2, "=SERIE.JOUR.OUVRE.INTL(DATE(2024;1;1);5;11;B1:B2)", buildDateSerial(2024, 1, 9), "=WORKDAY.INTL(DATE(2024,1,1),5,11,B1:B2)"],
    [2, 2, '=NB.JOURS.OUVRES.INTL(DATE(2024;1;1);DATE(2024;1;10);"0000011";B1:B2)', 6, '=NETWORKDAYS.INTL(DATE(2024,1,1),DATE(2024,1,10),"0000011",B1:B2)'],
    [3, 2, "=EPOCHTODATE(0;2)", buildDateSerial(1970, 1, 1), "=EPOCHTODATE(0,2)"],
  ], {locale: "fr-FR"});
});
it("evaluates the next scalar formula batch end to end", async () => {
  await check([
    [0, 0, "=IFS(FALSE,1,TRUE,2)", 2], [0, 1, '=SWITCH("b","a",1,"b",2,0)', 2],
    [0, 2, "=XOR(TRUE,FALSE,TRUE)", false], [1, 0, '=CHAR(65)&T("!")', "A!"],
    [1, 1, '=CODE("A")+N(TRUE)+N("7")', 66],
  ]);
});
it("evaluates the next scalar math batch end to end", async () => {
  await check([
    [0, 0, "=PI()", Math.PI, undefined, 2], [0, 1, "=SQRT(81)", 9], [0, 2, "=SIGN(-42)", -1],
    [1, 0, "=EXP(1)", Math.E, undefined, 2], [1, 1, "=LOG(8,2)+LOG10(1000)", 6, undefined, 2],
    [1, 2, "=DEGREES(PI())+LN(EXP(2))", 182, undefined, 2], [2, 0, "=RADIANS(180)", Math.PI, undefined, 2],
  ]);
});
it("canonicalizes and evaluates localized scalar math formulas", async () => {
  await check([
    [0, 0, "=RACINE(81)", 9, "=SQRT(81)"], [0, 1, "=SIGNE(-5)", -1, "=SIGN(-5)"],
    [0, 2, "=DEGRES(PI())", 180, "=DEGREES(PI())", 2],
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
