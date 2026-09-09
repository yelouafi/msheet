import {ErrorType} from "@msheet/core/errors";
import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntimeOptions} from "../index";

type Case = [row: number, col: number, input: string, expected: string | number | boolean | {type: ErrorType}, canonical?: string, precision?: number];
it("evaluates the next lookup/reference batch end to end", async () => {
  await check([
    [1, 0, "apples", "apples"], [1, 1, "10", 10], [2, 0, "bananas", "bananas"], [2, 1, "20", 20], [3, 0, "carrots", "carrots"], [3, 1, "30", 30],
    [5, 0, "Q1", "Q1"], [5, 1, "Q2", "Q2"], [5, 2, "Q3", "Q3"], [6, 0, "100", 100], [6, 1, "125", 125], [6, 2, "150", 150],
    [1, 3, '=VLOOKUP("bananas",A2:B4,2,FALSE)', 20],
    [2, 3, '=INDEX(B2:B4,MATCH("carrots",A2:A4,0))', 30],
    [3, 3, "=CHOOSE(2,ROWS(A2:A4),COLUMNS(A2:B4),99)", 2], [4, 3, "=ROW()+COLUMN()", 9],
    [5, 3, '=HLOOKUP("Q2",A6:C7,2,FALSE)', 125],
  ]);
});
it("evaluates the next xlookup/xmatch batch end to end", async () => {
  await check([
    [0, 0, "apples", "apples"], [0, 1, "10", 10], [1, 0, "bananas", "bananas"], [1, 1, "20", 20],
    [2, 0, "bananas", "bananas"], [2, 1, "25", 25], [3, 0, "carrots", "carrots"], [3, 1, "30", 30],
    [5, 0, "1", 1], [5, 1, "3", 3], [5, 2, "5", 5], [5, 3, "9", 9],
    [7, 0, "100", 100], [7, 1, "125", 125], [7, 2, "150", 150], [7, 3, "175", 175],
    [0, 3, '=XMATCH("bananas",A1:A4,0,-1)', 3],
    [1, 3, '=XLOOKUP("bananas",A1:A4,B1:B4,"missing",0,-1)', 25],
    [2, 3, '=XLOOKUP(6,A6:D6,A8:D8,"missing",-1)', 150],
    [3, 3, '=XLOOKUP("pears",A1:A4,B1:B4,"missing")', "missing"],
  ]);
});
it("canonicalizes and evaluates localized lookup/reference formulas", async () => {
  await check([
    [0, 0, "apples", "apples"], [1, 0, "bananas", "bananas"], [2, 0, "carrots", "carrots"],
    [0, 1, "10", 10], [1, 1, "20", 20], [2, 1, "30", 30],
    [0, 3, '=RECHERCHEV("ban*";A1:B3;2;FAUX)', 20, '=VLOOKUP("ban*",A1:B3,2,FALSE)'],
    [1, 3, '=RECHERCHEX("ban*";A1:A3;B1:B3;"raté";2)', 20, '=XLOOKUP("ban*",A1:A3,B1:B3,"raté",2)'],
    [2, 3, '=EQUIVX("ban*";A1:A3;2)', 2, '=XMATCH("ban*",A1:A3,2)'],
    [3, 3, "=LIGNE()+COLONNE()", 8, "=ROW()+COLUMN()"],
  ], {locale: "fr-FR"});
});
it("evaluates #N/A-aware functions and no-match branches end to end", async () => {
  await check([
    [0, 0, "=NA()", {type: ErrorType.NA}], [0, 1, "=ESTNA(A1)", true, "=ISNA(A1)"], [0, 2, "=ESTERR(A1)", false, "=ISERR(A1)"],
    [1, 0, "=SI.NON.DISP(A1;99)", 99, "=IFNA(A1,99)"],
    [1, 1, "=IFS(FALSE;1)", {type: ErrorType.NA}, "=IFS(FALSE,1)"],
    [1, 2, '=SWITCH("x";"a";1;"b";2)', {type: ErrorType.NA}, '=SWITCH("x","a",1,"b",2)'],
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
