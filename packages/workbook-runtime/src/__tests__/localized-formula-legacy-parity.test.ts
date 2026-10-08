import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntimeOptions} from "../index";

it("uses semicolon-separated formulas when the decimal separator is explicitly comma", async () => {
  await check({locale: "en-US", decimalSeparator: ","}, [["=SUM(1,5;2)", "=SUM(1.5,2)", 3.5]]);
});
it("keeps comma-separated function arguments unambiguous", async () => {
  await check(undefined, [["=SUM(1,2)", "=SUM(1,2)", 3]]);
});
it("canonicalizes localized French logical formulas on storage", async () => {
  await check({locale: "fr-FR"}, [["=SI(VRAI; 1; 2)", "=IF(TRUE, 1, 2)", 1]]);
});
it("canonicalizes localized French boolean functions on storage", async () => {
  await check({locale: "fr-FR"}, [["=VRAI()", "=TRUE()", true]]);
});
it("evaluates localized scalar catch-up functions", async () => {
  await check({locale: "fr-FR"}, [['=SIERREUR(TROUVE("x";"abc");99)', '=IFERROR(FIND("x","abc"),99)', 99], ["=DATE(2024;1;2)", "=DATE(2024,1,2)", 45293]]);
});

async function check(settings: WorkbookRuntimeOptions["settings"], cases: [string, string, number | boolean][]) {
  const sheetId = "sheet-1", runtime = createWorkbookRuntime({rows: 20, cols: 10, settings, formulaFunctionPacks: fullPreset}, () => {});
  try {
    for (const [col, [input, canonical, value]] of cases.entries()) {
      const before = runtime.snapshot().document();
      const result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col, input}]});
      expect(result.status).toBe("committed");
      if (result.status !== "committed") throw new Error("Expected localized formula commit");
      const expected = {input: canonical, value: typeof value === "boolean" ? value : {kind: "number", value}};
      expect(runtime.snapshot().cell(sheetId, {row: 0, col})).toMatchObject(expected);
      const after = runtime.snapshot().document();
      await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
      await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
      expect(runtime.snapshot().cell(sheetId, {row: 0, col})).toMatchObject(expected);
      const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks: fullPreset}, () => {});
      expect(loaded.status).toBe("loaded");
      if (loaded.status !== "loaded") throw new Error("Expected localized formula reload");
      try {
        expect(loaded.runtime.snapshot().document()).toEqual(after);
        expect(loaded.runtime.snapshot().cell(sheetId, {row: 0, col})).toMatchObject(expected);
      } finally {loaded.runtime.dispose();}
    }
  } finally {runtime.dispose();}
}
