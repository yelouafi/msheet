import { expect, it, vi } from "vitest";
import type { ConditionalFormatCondition } from "@msheet/core/types";
import { decodeDocumentPivotRuleFormulas } from "../features/document-pivot-rule-formulas";
import { createPivotFormulaProgram, movePivotFormulaProgram, readPivotFormulaProgram } from "../features/pivot-formula-program";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const scope = {kind: "pivotTableValues" as const, pivotTableId: "report", measureId: "sum"};
const owner = {scope, sheetId: "new", sheetName: "New", anchor: {row: 2, col: 3}};
const condition: ConditionalFormatCondition = {type: "colorScale", minColor: "#000000", maxColor: "#ffffff",
  min: {type: "formula", value: {kind: "formula", formula: "=B2"}},
  max: {type: "formula", value: {kind: "formula", formula: "=C2"}}};
function saved() {
  const slots = ["=B2", "=C2"].map(formula => {
    const initial = createPivotFormulaProgram({formula, formulaAnchor: {row: 1, col: 1},
      reportAnchor: {row: 0, col: 0}, host: {id: "old", name: "Old"}}, budget());
    return {formula, program: movePivotFormulaProgram(initial, {host: {id: owner.sheetId, name: owner.sheetName}, anchor: owner.anchor}, budget())};
  });
  return JSON.parse(JSON.stringify({scope, slots}));
}
it("owns every threshold program and replays it after report movement", () => {
  const input = saved(), decoded = decodeDocumentPivotRuleFormulas(input, owner, condition, budget());
  expect(decoded).toEqual(input);
  expect(decoded.slots.map(slot => readPivotFormulaProgram(slot.program, {row: 1, col: 1}, budget()).formula)).toEqual(["=E4", "=F4"]);
  input.scope.measureId = "count"; input.slots[0].program.basis.formula = "=0";
  expect(decoded.scope.measureId).toBe("sum");
  expect(decoded.slots[0].program.basis.formula).toBe("=B2");
  expect(Object.isFrozen(decoded.slots[0].program.transforms)).toBe(true);
});
it("rejects another report or measure even at the same location, and checks each program placement", () => {
  for (const key of ["pivotTableId", "measureId"] as const) {
    const input = saved(); input.scope[key] = "different";
    expect(() => decodeDocumentPivotRuleFormulas(input, owner, condition, budget())).toThrow("scope");
  }
  const input = saved(); input.slots[1].program.transforms[0].anchor.row++;
  expect(() => decodeDocumentPivotRuleFormulas(input, owner, condition, budget())).toThrow("placement");
});
it("rejects missing, duplicate and stale operands without relying on generated cell coverage", () => {
  const missing = saved(); missing.slots.pop();
  expect(() => decodeDocumentPivotRuleFormulas(missing, owner, condition, budget())).toThrow("Missing");
  const duplicate = saved(); duplicate.slots.push(duplicate.slots[0]);
  expect(() => decodeDocumentPivotRuleFormulas(duplicate, owner, condition, budget())).toThrow("duplicate");
  const stale = saved(); stale.slots[0].formula = "=D2";
  expect(() => decodeDocumentPivotRuleFormulas(stale, owner, condition, budget())).toThrow("Unexpected");
});
it("shares equal operand labels and allows historical bases distinct from their labels", () => {
  const input = saved(); input.slots.pop(); input.slots[0].program.basis.formula = "=D2";
  const repeated: ConditionalFormatCondition = {...condition, max: {type: "formula", value: {kind: "formula", formula: "=B2"}}};
  const decoded = decodeDocumentPivotRuleFormulas(input, owner, repeated, budget());
  expect(decoded.slots).toHaveLength(1);
  expect(readPivotFormulaProgram(decoded.slots[0].program, {row: 1, col: 1}, budget()).formula).toBe("=G4");
});
it("rejects accessors without executing them and enforces decoding budgets", () => {
  for (const target of ["entry", "program", "scope"]) {
    const input = saved(), getter = vi.fn();
    if (target === "entry") Object.defineProperty(input.slots, "0", {get: getter});
    else if (target === "program") Object.defineProperty(input.slots[0], "program", {get: getter});
    else Object.defineProperty(input.scope, "measureId", {get: getter});
    expect(() => decodeDocumentPivotRuleFormulas(input, owner, condition, budget())).toThrow();
    expect(getter).not.toHaveBeenCalled();
  }
  expect(() => decodeDocumentPivotRuleFormulas(saved(), owner, condition,
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("maxMaterializedCells");
});
