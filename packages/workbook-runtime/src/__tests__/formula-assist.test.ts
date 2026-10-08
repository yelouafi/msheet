import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { createWorkbookRuntime } from "../index";
const cell = {row: 0, col: 0}, sheetId = "sheet-1";
it("uses version-owned names, settings and formula packs for owned suggestions/signatures", async () => {
  const runtime = createWorkbookRuntime({formulaFunctionPacks: [aggregates]}, () => {}), before = runtime.snapshot();
  const first = before.formulaAssist(sheetId, cell, "=SU", 3);
  expect(first.autocomplete?.suggestions.some(item => item.label === "SUM")).toBe(true);
  expect(before.formulaAssist(sheetId, cell, "=SUM(1,", 7).signature).toMatchObject({functionId: "sum", argumentIndex: 1});
  await runtime.execute({kind: "name.setRange", sheetId, name: "Sales", start: cell});
  expect(runtime.snapshot().formulaAssist(sheetId, cell, "=Sa", 3).autocomplete?.suggestions.some(item => item.label === "Sales")).toBe(true);
  expect(before.formulaAssist(sheetId, cell, "=Sa", 3).autocomplete?.suggestions.some(item => item.label === "Sales")).not.toBe(true);
  await runtime.execute({kind: "workbook.setSettings", settings: {functionLanguage: "fr"}});
  expect(runtime.snapshot().formulaAssist(sheetId, cell, "=SO", 3).autocomplete?.suggestions.some(item => item.label === "SOMME")).toBe(true);
  expect(Object.isFrozen(first.autocomplete?.suggestions)).toBe(true);
});
it("rejects invalid coordinates and bounds formula-assist work without affecting later reads", () => {
  const runtime = createWorkbookRuntime({calculationLimits: {maxCellReads: 8}}, () => {}), snapshot = runtime.snapshot();
  expect(() => snapshot.formulaAssist(sheetId, cell, "=123456789", 10)).toThrow();
  expect(() => snapshot.formulaAssist(sheetId, {row: -1, col: 0}, "=S", 2)).toThrow();
  expect(() => snapshot.formulaAssist(sheetId, cell, "=S", 99)).toThrow();
  expect(snapshot.formulaAssist(sheetId, cell, "x", 1)).toEqual({autocomplete: null, signature: null});
  expect(runtime.snapshot()).toBe(snapshot);
});
