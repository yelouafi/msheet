import { expect, it } from "vitest";
import { copySheetConditionalFormatRule, copySheetValidationRule } from "../features/sheet-copy-rules";
import { createPivotFormulaProgram, readPivotFormulaProgram } from "../features/pivot-formula-program";
import { ownData, type Immutable } from "../internal/owned-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { AuthoredConditionalFormatRule, AuthoredDataValidationRule } from "../model/workbook";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const owners = {source: {id: "s", name: "Data"}, target: {id: "copy", name: "Copied"}, tables: [{from: "Sales", to: "Sales_2"}], pivotIds: {p: "new-p"}};
const origin = {row: 0, col: 0}, ranges = [{start: origin, end: {row: 10, col: 0}}];

it("copies validation list owners and formulas without changing coverage", () => {
  const rule = ownData<AuthoredDataValidationRule>({id: "r", ranges, allowBlank: true, invalidBehavior: "reject",
    condition: {kind: "customFormula", formula: "=Data!A1>SUM(Sales[Amount])", formulaAnchor: origin}});
  expect(copySheetValidationRule(rule, "new-r", owners, budget())).toMatchObject({id: "new-r", ranges,
    condition: {formula: "=Copied!A1>SUM(Sales_2[Amount])"}});
  const list = ownData<Immutable<AuthoredDataValidationRule>>({...rule, condition: {kind: "list", source: {kind: "reference", formula: "=Data!$A$1:$A$11"}, formulaAnchor: {row: 0, col: 0}}});
  expect(copySheetValidationRule(list, "new-r", owners, budget())).toMatchObject({condition: {source: {kind: "reference", formula: "=Copied!$A$1:$A$11"}}});
  expect(list.condition).toMatchObject({source: {kind: "reference", formula: "=Data!$A$1:$A$11"}});
});

it("copies a Choices named list at the exact 13 expression-step budget boundary", () => {
  const rule = ownData<AuthoredDataValidationRule>({id: "r", ranges, allowBlank: true, invalidBehavior: "reject",
    condition: {kind: "list", source: {kind: "namedRange", name: "Choices"}}});
  const short = createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 12}));
  expect(() => copySheetValidationRule(rule, "new-r", owners, short))
    .toThrow("Calculation limit exceeded: maxExpressionSteps");
  // The existing Sales -> Sales_2 owner mapping costs 1 + 5 + 7 steps.
  // A synthetic named-list slot must not incur expression rewriting charges.
  const exact = createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 13}));
  expect(copySheetValidationRule(rule, "new-r", owners, exact)).toEqual({
    id: "new-r", ranges: [{start: {row: 0, col: 0}, end: {row: 10, col: 0}}],
    allowBlank: true, invalidBehavior: "reject", condition: {kind: "list", source: {kind: "namedRange", name: "Choices"}},
  });
  expect(exact.remaining("maxExpressionSteps")).toBe(0);
  expect(rule).toEqual({id: "r", ranges: [{start: {row: 0, col: 0}, end: {row: 10, col: 0}}],
    allowBlank: true, invalidBehavior: "reject", condition: {kind: "list", source: {kind: "namedRange", name: "Choices"}}});
});

it("rewrites bound condition labels while moving structural binding owners", () => {
  const formula = "=Data!A1";
  const rule = ownData<AuthoredDataValidationRule>({id: "r", ranges, allowBlank: true, invalidBehavior: "reject",
    condition: {kind: "customFormula", formula, formulaAnchor: origin}, formulaBindings: [{formula,
      bindings: [{range: ranges[0]!, basis: {formula, anchor: origin, host: owners.source, target: owners.source}, transforms: []}]}]});
  const copied = copySheetValidationRule(rule, "new-r", owners, budget());
  expect(copied.condition).toEqual({...rule.condition, formula: "=Copied!A1"});
  expect(copied.formulaBindings![0]!.formula).toBe("=Copied!A1");
  expect(copied.formulaBindings![0]!.bindings[0]!.basis.host.id).toBe("copy");
  expect(copied.formulaBindings![0]!.bindings[0]!.transforms).toContainEqual({kind: "renameSheet", sheetId: "copy", oldName: "Data", newName: "Copied"});
});

it("copies Pivot-scoped rules and retained programs together, rejecting missing owners", () => {
  const formula = "=Data!A1", scope = {kind: "pivotTableValues" as const, pivotTableId: "p", measureId: "sum"};
  const rule = ownData<AuthoredConditionalFormatRule>({id: "r", ranges, priority: 1, format: {}, scope,
    condition: {type: "formula", formula}, pivotFormulas: {scope, slots: [{formula,
      program: createPivotFormulaProgram({formula, formulaAnchor: origin, reportAnchor: origin, host: owners.source}, budget())}]}});
  const copied = copySheetConditionalFormatRule(rule, "new-r", owners, budget());
  expect(copied.scope?.pivotTableId).toBe("new-p");
  expect(copied.pivotFormulas!.scope).toEqual(copied.scope);
  expect(copied.condition).toEqual({type: "formula", formula: "=Copied!A1"});
  expect(readPivotFormulaProgram(copied.pivotFormulas!.slots[0]!.program, origin, budget()).formula).toBe("=Copied!A1");
  expect(() => copySheetConditionalFormatRule(rule, "new-r", {...owners, pivotIds: {}}, budget())).toThrow("Missing copied rule Pivot owner");
  expect(rule.scope?.pivotTableId).toBe("p");
  const direct = ownData<AuthoredConditionalFormatRule>({id: "r", ranges, priority: 1, format: {}, condition: {type: "formula", formula}});
  expect(copySheetConditionalFormatRule(direct, "new-r", owners, budget()).condition).toEqual({type: "formula", formula: "=Copied!A1"});
});
