import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime} from "../index";

it("reads the committed volatile closure across sheets and drops edited dependents", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    expect((await runtime.execute({kind: "sheet.create", name: "Sheet2"})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
      {row: 0, col: 0, input: "=NOW()"}, {row: 0, col: 1, input: "=A1+1"},
      {row: 0, col: 3, input: "=SUM(E1:E3)"},
    ]})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 0, col: 2, input: "=Sheet1!B1"}]})).status).toBe("committed");
    const before = runtime.snapshot();
    expect(before.volatileDependentFormulas()).toEqual([
      {sheetId: "sheet-1", row: 0, col: 0}, {sheetId: "sheet-1", row: 0, col: 1}, {sheetId: "sheet-2", row: 0, col: 2},
    ]);
    expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "=5"}]})).status).toBe("committed");
    expect(runtime.snapshot().volatileDependentFormulas()).toEqual([{sheetId: "sheet-1", row: 0, col: 0}]);
    expect(runtime.snapshot().cell("sheet-2", {row: 0, col: 2})?.value).toEqual({kind: "number", value: 5});
    expect(before.volatileDependentFormulas()).toHaveLength(3);
  } finally {runtime.dispose();}
});
