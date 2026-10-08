import type { CellCoord, ConditionalFormatCondition, ConditionalFormatPivotScope } from "@msheet/core/types";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { readDocumentRecord as record } from "../model/document-record";
import type { PivotRuleFormulas } from "../model/pivot-rule-formulas";
import { decodeDocumentPivotFormulaProgram } from "./document-pivot-formula-program";
import { collectRuleFormulas } from "./document-rule-formula-slots";

/** Owner and condition come from the decoded rule and its resolved report.
 * Check semantic identity even when two reports occupy the same coordinates.
 * Complete slots are required regardless of the current result population. */
export function decodeDocumentPivotRuleFormulas(input: unknown, owner: {
  readonly scope: Immutable<ConditionalFormatPivotScope>;
  readonly sheetId: string;
  readonly sheetName: string;
  readonly anchor?: Immutable<CellCoord>;
}, condition: Immutable<ConditionalFormatCondition>, budget: CalculationBudget) {
  const value = record(input, ["scope", "slots"]);
  const scope = record(value.scope, ["kind", "pivotTableId", "measureId"]);
  if (scope.kind !== "pivotTableValues" || typeof scope.pivotTableId !== "string" || !scope.pivotTableId.trim()
    || typeof scope.measureId !== "string" || !scope.measureId.trim()
    || scope.kind !== owner.scope.kind || scope.pivotTableId !== owner.scope.pivotTableId || scope.measureId !== owner.scope.measureId)
    throw new TypeError("Pivot formula scope disagrees with its owner.");
  budget.charge("maxExpressionSteps", scope.pivotTableId.length + scope.measureId.length);
  const formulas = collectRuleFormulas({family: "conditionalFormat", value: condition}, budget);
  const expected = new Set(formulas), seen = new Set<string>();
  const inputSlots = value.slots;
  if (!Array.isArray(inputSlots) || Object.getPrototypeOf(inputSlots) !== Array.prototype)
    throw new TypeError("Invalid Pivot rule formula slots.");
  budget.charge("maxMaterializedCells", inputSlots.length + formulas.length);
  const slots: PivotRuleFormulas["slots"][number][] = [];
  for (let i = 0; i < inputSlots.length; i++) {
    const field = Object.getOwnPropertyDescriptor(inputSlots, String(i));
    if (!field || !("value" in field)) throw new TypeError("Invalid Pivot rule formula slot entry.");
    const slot = record(field.value, ["formula", "program"]);
    if (typeof slot.formula !== "string" || !expected.has(slot.formula) || seen.has(slot.formula))
      throw new TypeError("Unexpected or duplicate Pivot rule formula slot.");
    budget.charge("maxExpressionSteps", slot.formula.length);
    seen.add(slot.formula);
    slots.push({formula: slot.formula, program: decodeDocumentPivotFormulaProgram(slot.program, owner, budget)});
  }
  if (seen.size !== expected.size) throw new TypeError("Missing Pivot rule formula slot.");
  return ownData<PivotRuleFormulas>({scope: {kind: "pivotTableValues", pivotTableId: scope.pivotTableId, measureId: scope.measureId}, slots});
}
