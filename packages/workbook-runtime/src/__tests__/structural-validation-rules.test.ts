import { expect, it } from "vitest";
import { WorkbookRuntime } from "../WorkbookRuntime";
import { prepareStructuralWorkbookBase } from "../prepare-structural-workbook-base";
import { validateCommandWrites } from "../validate-command-writes";
import { createFormulaEnvironment } from "../formula-environment";
import { ownData } from "../internal/owned-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { AuthoredDataValidationRule } from "../model/workbook";
const limits = resolveCalculationLimits(), budget = () => createCalculationBudget(limits);
const registry = createFormulaEnvironment([]);

it("prepares validation coverage and operand bindings through the structural workbook stage", async () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 10, col: 0, input: "1"}, {row: 15, col: 1, input: "8"}, {row: 16, col: 1, input: "0"},
  ]});
  const before = runtime.read(), state = before.state, source = state.document.sheets["sheet-1"];
  const rule: AuthoredDataValidationRule = {id: "r", ranges: [{start: {row: 0, col: 0}, end: {row: 14, col: 0}}],
    condition: {kind: "customFormula", formula: "=B6>3", formulaAnchor: {row: 0, col: 0}}, allowBlank: false, invalidBehavior: "reject"};
  const document = ownData({...state.document, sheets: {...state.document.sheets, [source.id]: {...source, dataValidationRules: [rule]}}});
  const prepared = prepareStructuralWorkbookBase(document, source.id, "row", "insert", 5, 1, budget());
  const next = prepared.document.sheets[source.id].dataValidationRules!;
  expect(next).toHaveLength(1); expect(next[0].id).toBe("r");
  expect(next[0].ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 15, col: 0}}]);
  expect(next[0].formulaBindings).toHaveLength(1);
  const steps = [{command: {kind: "cells.write" as const, sheetId: source.id, writes: [{row: 11, col: 0, input: "1"}]}}];
  expect(validateCommandWrites(ownData({...state, document: prepared.document}), steps, registry, limits, budget())).toEqual([]);
  const again = prepareStructuralWorkbookBase(prepared.document, source.id, "row", "insert", 5, 1, budget());
  expect(again.document.sheets[source.id].dataValidationRules![0].ranges[0].end.row).toBe(16);
  expect(runtime.read()).toBe(before);
});

it("removes validation rules whose entire coverage is deleted", () => {
  const runtime = new WorkbookRuntime({rows: 30, cols: 10}, () => {}), document = runtime.read().state.document, source = document.sheets["sheet-1"];
  const rule: AuthoredDataValidationRule = {id: "r", ranges: [{start: {row: 5, col: 0}, end: {row: 6, col: 0}}],
    condition: {kind: "number", mode: "decimal", operator: "greaterThan", operand: {kind: "formula", formula: "=B1"}},
    allowBlank: false, invalidBehavior: "reject"};
  const input = ownData({...document, sheets: {...document.sheets, [source.id]: {...source, dataValidationRules: [rule]}}});
  const result = prepareStructuralWorkbookBase(input, source.id, "row", "delete", 5, 2, budget());
  expect(result.document.sheets[source.id].dataValidationRules).toEqual([]);
  expect(input.sheets[source.id].dataValidationRules).toHaveLength(1);
});
