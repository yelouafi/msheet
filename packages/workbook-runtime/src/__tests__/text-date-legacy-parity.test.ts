import {expect, it} from "vitest";
import {buildDateSerial} from "@msheet/core/temporal";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntimeOptions} from "../index";

type Case = [row: number, col: number, input: string, expected: string | number, canonical?: string, precision?: number];
it("evaluates Excel Unicode text character semantics end to end", async () => {
  await check([
    [0, 0, '=LEFT("😀x",1)', "😀"], [0, 1, '=RIGHT("x😀",1)', "😀"],
    [0, 2, '=MID("x😀y",2,1)', "😀"], [1, 0, '=LEN("😀")', 1],
    [1, 1, '=REPLACE("😀x",1,1,"Z")', "Zx"], [1, 2, '=FIND("y","x😀y")', 3],
    [2, 0, '=SEARCH("y","x😀y")', 3],
  ]);
});
it("evaluates the next scalar date batch end to end", async () => {
  await check([
    [0, 0, "=EDATE(DATE(2024,1,31),1)", buildDateSerial(2024, 2, 29)],
    [0, 1, "=EOMONTH(DATE(2024,1,15),1)", buildDateSerial(2024, 2, 29)],
    [0, 2, '=DATEDIF(DATE(2001,6,1),DATE(2002,8,15),"YM")', 2],
    [1, 0, "=DAYS(DATE(2024,1,10),DATE(2024,1,1))", 9],
    [1, 1, "=WEEKNUM(DATE(2021,1,1),21)", 53], [1, 2, "=ISOWEEKNUM(DATE(2021,1,1))", 53],
  ]);
});
it("canonicalizes and evaluates localized scalar date formulas", async () => {
  await check([
    [0, 0, "=MOIS.DECALER(DATE(2024;1;31);1)", buildDateSerial(2024, 2, 29), "=EDATE(DATE(2024,1,31),1)"],
    [0, 1, "=FIN.MOIS(DATE(2024;1;15);1)", buildDateSerial(2024, 2, 29), "=EOMONTH(DATE(2024,1,15),1)"],
    [0, 2, "=JOURS(DATE(2024;1;10);DATE(2024;1;1))", 9, "=DAYS(DATE(2024,1,10),DATE(2024,1,1))"],
    [1, 0, "=NO.SEMAINE(DATE(2021;1;1);21)", 53, "=WEEKNUM(DATE(2021,1,1),21)"],
    [1, 1, "=NO.SEMAINE.ISO(DATE(2021;1;1))", 53, "=ISOWEEKNUM(DATE(2021,1,1))"],
  ], {locale: "fr-FR"});
});
it("evaluates the business-date batch end to end", async () => {
  await check([
    [0, 1, "=DATE(2024,1,3)", buildDateSerial(2024, 1, 3)], [1, 1, "=DATE(2024,1,8)", buildDateSerial(2024, 1, 8)],
    [0, 2, "=WORKDAY(DATE(2024,1,1),5,B1:B2)", buildDateSerial(2024, 1, 10)],
    [1, 2, "=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,10),B1:B2)", 6],
    [2, 2, "=YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),1)", 0.5765027322, undefined, 10],
  ]);
});
it("canonicalizes and evaluates localized business-date formulas", async () => {
  await check([
    [0, 1, "=DATE(2024;1;3)", buildDateSerial(2024, 1, 3), "=DATE(2024,1,3)"],
    [1, 1, "=DATE(2024;1;8)", buildDateSerial(2024, 1, 8), "=DATE(2024,1,8)"],
    [0, 2, "=SERIE.JOUR.OUVRE(DATE(2024;1;1);5;B1:B2)", buildDateSerial(2024, 1, 10), "=WORKDAY(DATE(2024,1,1),5,B1:B2)"],
    [1, 2, "=NB.JOURS.OUVRES(DATE(2024;1;1);DATE(2024;1;10);B1:B2)", 6, "=NETWORKDAYS(DATE(2024,1,1),DATE(2024,1,10),B1:B2)"],
    [2, 2, "=FRACTION.ANNEE(DATE(2012;1;1);DATE(2012;7;30);1)", 0.5765027322, "=YEARFRAC(DATE(2012,1,1),DATE(2012,7,30),1)", 10],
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
