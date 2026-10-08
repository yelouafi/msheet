import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACK as aggregates } from "@msheet/formula-pack-aggregates";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { rewriteStructuralGeneratedFormulaReferences as rewrite } from "../features/structural-generated-formula-references";
import { AxisSplice } from "../internal/axis-splice";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const regions = [{id: "pivot", range: {start: {row: 4, col: 1}, end: {row: 7, col: 2}}, destination: {row: 4, col: 1}}];
it("rewrites a mixed generated/worksheet reference into a qualified union", () => {
  expect(rewrite("=SUM(Report!$B6:B$9)+Other!B9", "Host", "Report", regions, "row", new AxisSplice("insert", 20, 5, 3), budget()))
    .toBe("=SUM((Report!$B6:B$8,Report!$B12:B$12))+Other!B9");
});
it("keeps generated references alive while invalidating deleted worksheet references", () => {
  expect(rewrite("=B6+A6", "Report", "Report", regions, "row", new AxisSplice("delete", 20, 5, 2), budget())).toBe("=B6+#REF!");
});
it("retains reversed endpoint direction and absolute flags in each area", () => {
  expect(rewrite("=SUM(B$9:$B6)", "Report", "Report", regions, "row", new AxisSplice("insert", 20, 5, 3), budget()))
    .toBe("=SUM((B$8:$B6,B$12:$B12))");
});
it("evaluates the rewritten union without including unrelated cells in the gap", async () => {
  const runtime = new WorkbookRuntime({rows: 20, formulaFunctionPacks: [aggregates]}, () => {});
  const formula = rewrite("=SUM(B6:B9)", "Sheet1", "Sheet1", regions, "row", new AxisSplice("insert", 20, 5, 3), budget());
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 5, col: 1, input: "1"}, {row: 6, col: 1, input: "2"}, {row: 7, col: 1, input: "3"},
    {row: 8, col: 1, input: "1000"}, {row: 11, col: 1, input: "4"}, {row: 0, col: 0, input: formula},
  ]})).status).toBe("committed");
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 10});
});
