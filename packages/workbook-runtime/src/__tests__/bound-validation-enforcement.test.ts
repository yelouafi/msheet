import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { createFormulaEnvironment } from "../formula-environment";
import { validateCommandWrites } from "../validate-command-writes";
import { prepareStructuralFormulaBindings } from "../features/structural-formula-bindings";
import { AxisSplice } from "../internal/axis-splice";
import { ownData } from "../internal/owned-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { AuthoredDataValidationRule } from "../model/workbook";

it("enforces rule-owned bindings against a settled command candidate", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 11, col: 0, input: "1"}, {row: 16, col: 1, input: "8"}, {row: 17, col: 1, input: "0"},
  ]});
  const original = runtime.read(), state = original.state, sheet = state.document.sheets["sheet-1"];
  const limits = resolveCalculationLimits(), budget = () => createCalculationBudget(limits), registry = createFormulaEnvironment([]);
  const host = {id: sheet.id, name: sheet.name}, formula = "=B6>3";
  const programs = prepareStructuralFormulaBindings({formula, anchor: {row: 0, col: 0}, host, target: host},
    [{start: {row: 0, col: 0}, end: {row: 14, col: 0}}], "row", new AxisSplice("insert", 29, 5, 1), budget());
  const rule: AuthoredDataValidationRule = {id: "r", ranges: [{start: {row: 0, col: 0}, end: {row: 15, col: 0}}],
    condition: {kind: "customFormula", formula, formulaAnchor: {row: 0, col: 0}}, allowBlank: false, invalidBehavior: "reject",
    formulaBindings: [{formula, bindings: programs}]};
  const candidate = (attached: AuthoredDataValidationRule) => ownData({...state, document: {...state.document,
    sheets: {...state.document.sheets, [sheet.id]: {...sheet, dataValidationRules: [attached]}}}});
  const steps = [{command: {kind: "cells.write" as const, sheetId: sheet.id, writes: [{row: 11, col: 0, input: "1"}]}}];
  expect(validateCommandWrites(candidate(rule), steps, registry, limits, budget())).toEqual([]);
  const missing = {...rule, formulaBindings: [{formula, bindings: []}]};
  expect(() => validateCommandWrites(candidate(missing), steps, registry, limits, budget())).toThrow("Missing");
  expect(runtime.read()).toBe(original);
});
