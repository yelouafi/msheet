import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";

it("localizes formula text before searching formulas", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, settings: {locale: "fr-FR", decimalSeparator: ","},
    formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  const sheetId = "sheet-1";
  try {
    const before = runtime.snapshot();
    const result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "=SOMME(1;2)"}]});
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after.document());
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
    try {
      for (const snapshot of [runtime.snapshot(), loaded.runtime.snapshot()]) {
        expect(snapshot.cell(sheetId, {row: 0, col: 0})?.input).toBe("=SUM(1,2)");
        expect(snapshot.findCells({sheetId, query: "SOMME", lookIn: "formulas"})).toMatchObject([
          {sheetId, address: "A1", text: "=SOMME(1;2)"},
        ]);
      }
    } finally {loaded.runtime.dispose();}
  } finally {runtime.dispose();}
});
