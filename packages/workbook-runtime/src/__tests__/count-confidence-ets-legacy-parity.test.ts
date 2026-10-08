import {buildDateSerial} from "@msheet/core/temporal";
import {ErrorType} from "@msheet/core/errors";
import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntimeOptions} from "../index";

type Case = [row: number, col: number, input: string, expected: string | number | boolean | {type: ErrorType}, canonical?: string, precision?: number];
const forecastEtsSampleValues = [
  2644539,
  2359800,
  2925918,
  3024973,
  3177100,
  3419595,
  3649702,
  3650668,
  3191526,
  3249428,
  2971484,
  3074209,
  2785466,
  2515361,
  3105958,
  3139059,
  3380355,
  3612886,
  3765824,
  3771842,
  3356365,
  3490100,
  3163659,
  3167124,
  2883810,
  2610667,
  3129205,
  3200527,
  3547804,
  3766323,
  3935589,
  3917884,
  3564970,
  3602455,
  3326859,
  3441693,
  3211600,
  2998119,
  3472440,
  3563007,
  3820570,
  4107195,
  4284443,
  4356216,
  3819379,
  3844987,
  3478890,
  3443039,
  3204637,
  2966477,
  3593364,
  3604104,
  3933016,
  4146797,
  4176486,
  4347059,
  3781168,
] as const;

it("evaluates date parts and updated COUNT semantics in formulas", async () => {
  await check([
    [0, 0, "1/2/2024", buildDateSerial(2024, 1, 2)], [1, 0, '="7"', "7"], [2, 0, "9", 9], [3, 0, "=NA()", {type: ErrorType.NA}],
    [0, 1, "=YEAR(A1)+MONTH(A1)+DAY(A1)", 2027], [1, 1, '=COUNT(NA(),NOT(FALSE),"1"&"2",A2:A4)', 3],
  ]);
});
it("evaluates CONFIDENCE.T end to end, including truncation and localized names", async () => {
  await check([[0, 0, "=CONFIDENCE.T(0.05,1,50)", 0.284196855, undefined, 9], [1, 0, "=CONFIDENCE.T(0.05,1,1.9)", {type: ErrorType.DIV0}]]);
  await check([[0, 0, "=INTERVALLE.CONFIANCE.STUDENT(0,05;1;50,9)", 0.284196855, "=CONFIDENCE.T(0.05,1,50.9)", 9]], {locale: "fr-FR"});
});
it("evaluates the FORECAST.ETS family end to end on the Excel sample series", async () => {
  const sample: Case[] = forecastEtsSampleValues.flatMap((value, index): Case[] => [[index, 0, String(index + 1), index + 1], [index, 1, String(value), value]]);
  await check([...sample,
    [0, 3, "=FORECAST.ETS(6,{2;4;6;8;10},{1;2;3;4;5},0)", 12],
    [1, 3, "=FORECAST.ETS.CONFINT(6,{2;4;6;8;10},{1;2;3;4;5},0.95,0)", 0],
    [2, 3, "=FORECAST.ETS.SEASONALITY(B1:B57,A1:A57)", 12], [3, 3, "=FORECAST.ETS.STAT(B1:B57,A1:A57,8)", 1],
  ], undefined, {rows: 100, cols: 12});
  await check([...sample, [0, 4, "=PREVISION.ETS.CARACTERESAISONNIER(B1:B57;A1:A57;1;0)", 12, "=FORECAST.ETS.SEASONALITY(B1:B57,A1:A57,1,0)"]], {locale: "fr-FR"}, {rows: 100, cols: 12});
}, 15000);

async function check(cases: Case[], settings?: WorkbookRuntimeOptions["settings"], dimensions = {rows: 20, cols: 10}) {
  const sheetId = "sheet-1", runtime = createWorkbookRuntime({...dimensions, settings, formulaFunctionPacks: fullPreset}, () => {});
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
