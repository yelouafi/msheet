import {expect, it} from "vitest";
import {projectPivotRuleFormulaLabels} from "../features/project-pivot-rule-formula-labels";
import {createPivotFormulaProgram, extendPivotFormulaProgram, readPivotFormulaProgram} from "../features/pivot-formula-program";
import {updatePivotRuleFormulas} from "../features/update-pivot-rule-formulas";
import {AxisSplice} from "../internal/axis-splice";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());

it("keeps coincident template operands distinct for generated Pivot callers and subsequent definition edits", () => {
  const host = {id: "report", name: "Report"}, target = {id: "data", name: "Data"}, anchor = {row: 0, col: 0};
  const scope = {kind: "pivotTableValues" as const, pivotTableId: "pivot", measureId: "sum"};
  const condition = {type: "cellValue" as const, operator: "between" as const,
    value: {kind: "formula" as const, formula: "=Data!A2"}, value2: {kind: "formula" as const, formula: "=Data!A3"}};
  const formulas = {scope, slots: [condition.value.formula, condition.value2.formula].map(formula => ({formula,
    program: extendPivotFormulaProgram(createPivotFormulaProgram({formula, formulaAnchor: anchor, reportAnchor: anchor, host}, budget()),
      target, "row", new AxisSplice("delete", 20, 1, 2), budget()),
  }))};
  const projected = projectPivotRuleFormulaLabels(condition, formulas, budget());
  expect(projected.condition).toEqual({...condition, value: {kind: "formula", formula: "=#REF!"}, value2: {kind: "formula", formula: "=(#REF!)"}});
  expect(projected.pivotFormulas.slots.map(slot => slot.program)).toEqual(formulas.slots.map(slot => slot.program));
  const definition = {scope, formulaAnchor: anchor, condition: projected.condition};
  const placement = {sheetId: host.id, sheetName: host.name, anchor};
  const updated = updatePivotRuleFormulas({definition, placement, formulas: projected.pivotFormulas}, {definition, placement}, budget());
  expect(updated.slots.map(slot => readPivotFormulaProgram(slot.program, {row: 3, col: 0}, budget()).formula))
    .toEqual(["=Data!A3", "=Data!A4"]);
  expect(projectPivotRuleFormulaLabels(projected.condition, updated, budget())).toEqual(projected);
});
