import { expect, it } from "vitest";
import type { ConditionalFormatCondition } from "@msheet/core/types";
import { updatePivotRuleFormulas } from "../features/update-pivot-rule-formulas";
import { extendPivotFormulaProgram, readPivotThresholdFormulaProgram } from "../features/pivot-formula-program";
import { AxisSplice } from "../internal/axis-splice";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const condition = (min: string, max?: string): ConditionalFormatCondition => ({type: "dataBar", color: "#4285f4",
  min: {type: "formula", value: {kind: "formula", formula: min}},
  ...(max ? {max: {type: "formula" as const, value: {kind: "formula" as const, formula: max}}} : {})});
function fixture() {
  const definition = {scope: {kind: "pivotTableValues" as const, pivotTableId: "report", measureId: "sum"},
    condition: condition("=Data!B2"), formulaAnchor: {row: 1, col: 1}};
  const placement = {sheetId: "s", sheetName: "Report", anchor: {row: 0, col: 0}};
  const initial = updatePivotRuleFormulas(undefined, {definition, placement}, budget());
  const formulas = {...initial, slots: initial.slots.map(slot => ({...slot, program: extendPivotFormulaProgram(slot.program,
    {id: "data", name: "Data"}, "row", new AxisSplice("insert", 10, 0, 2), budget())}))};
  return {definition, placement, formulas};
}
it("preserves an existing operand's history while a new operand starts at the current basis", () => {
  const previous = fixture();
  const next = {...previous, definition: {...previous.definition, condition: condition("=Data!B2", "=Data!C2")}};
  const result = updatePivotRuleFormulas(previous, next, budget());
  expect(result.slots.map(slot => readPivotThresholdFormulaProgram(slot.program, budget()).formula)).toEqual(["=Data!B4", "=Data!C2"]);
  expect(previous.formulas.slots).toHaveLength(1);
  const unchanged = updatePivotRuleFormulas(previous, previous, budget());
  expect(unchanged).toEqual(previous.formulas);
});
it("drops removed operands and shares repeated labels without resetting surviving history", () => {
  const previous = fixture();
  const repeated = updatePivotRuleFormulas(previous, {...previous, definition: {...previous.definition, condition: condition("=Data!B2", "=Data!B2")}}, budget());
  expect(repeated.slots).toHaveLength(1);
  expect(repeated.slots[0].program.transforms).toHaveLength(1);
  const empty = updatePivotRuleFormulas(previous, {...previous, definition: {...previous.definition, condition: {type: "dataBar", color: "#4285f4"}}}, budget());
  expect(empty.slots).toEqual([]);
});
it("resets history only for explicit anchor or semantic scope changes", () => {
  const previous = fixture();
  for (const definition of [
    {...previous.definition, formulaAnchor: {row: 2, col: 1}},
    {...previous.definition, scope: {...previous.definition.scope, measureId: "count"}},
  ]) {
    const result = updatePivotRuleFormulas(previous, {...previous, definition}, budget());
    expect(result.slots[0].program.transforms).toEqual([]);
    expect(result.slots[0].program.basis.formulaAnchor).toEqual(definition.formulaAnchor);
  }
});
it("rejects unsynchronized movement and corrupt previous history before editing", () => {
  const previous = fixture();
  expect(() => updatePivotRuleFormulas(previous, {...previous, placement: {...previous.placement, anchor: {row: 2, col: 2}}}, budget())).toThrow("synchronized");
  expect(() => updatePivotRuleFormulas({...previous, formulas: {...previous.formulas, slots: []}}, previous, budget())).toThrow("Missing");
});
