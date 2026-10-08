import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {captureWorkbookFormulaFunctionPacks, createWorkbookRuntime} from "../index";

it("accepts owned captures and rejects fabricated or serialized host capabilities", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), captured = captureWorkbookFormulaFunctionPacks([aggregates]);
  try {
    expect(Object.isFrozen(captured)).toBe(true);
    const before = runtime.snapshot();
    for (const value of [{}, JSON.parse(JSON.stringify(captured))])
      expect(() => runtime.setFormulaFunctionPacks(value as typeof captured)).toThrow("captured host formula-function packs");
    expect(runtime.snapshot()).toBe(before);
    expect((await runtime.setFormulaFunctionPacks(captured)).status).toBe("committed");
    await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "=SUM(1,2)"}]});
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 3});
  } finally {runtime.dispose();}
});
