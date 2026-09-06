import type { GeneratedReferenceRegion } from "../model/generated-reference-region";
import type { CellCoord, ConditionalFormatCondition, ConditionalFormatPivotScope } from "@msheet/core/types";
import type { AxisSplice } from "../internal/axis-splice";
import { equalData } from "../internal/equal-data";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { PivotRuleFormulas } from "../model/pivot-rule-formulas";
import type { RuleReferenceTransform } from "../model/rule-formula-binding";
import { decodeDocumentPivotRuleFormulas } from "./document-pivot-rule-formulas";
import { extendPivotFormulaProgram, movePivotFormulaProgram, transformPivotFormulaReferences } from "./pivot-formula-program";

type Owner = {readonly scope: Immutable<ConditionalFormatPivotScope>; readonly sheetId: string;
  readonly sheetName: string; readonly anchor: Immutable<CellCoord>};
type Change = {readonly kind: "moveReport"}
  | {readonly kind: "structural"; readonly target: {readonly id: string; readonly name: string}; readonly axis: "row" | "col"; readonly splice: AxisSplice; readonly generatedRegions?: readonly GeneratedReferenceRegion[]}
  | {readonly kind: "references"; readonly transform: Immutable<RuleReferenceTransform>};

/** Transform every operand under one budget and validate the resulting owner.
 * Root publishes only the complete result. Stable operand labels and semantic
 * scope survive; report/measure replacement belongs to definition editing. */
export function transformPivotRuleFormulas(input: Immutable<PivotRuleFormulas>, condition: Immutable<ConditionalFormatCondition>,
  previous: Owner, next: Owner, change: Change, budget: CalculationBudget) {
  if (!equalData(previous.scope, next.scope)) throw new TypeError("Pivot formula lifecycle cannot replace its semantic scope.");
  const decoded = decodeDocumentPivotRuleFormulas(input, previous, condition, budget);
  budget.charge("maxMaterializedCells", decoded.slots.length + 1);
  const slots = decoded.slots.map(slot => {
    const program = change.kind === "moveReport"
      ? movePivotFormulaProgram(slot.program, {host: {id: next.sheetId, name: next.sheetName}, anchor: next.anchor}, budget)
      : change.kind === "structural"
        ? extendPivotFormulaProgram(slot.program, change.target, change.axis, change.splice, budget, change.generatedRegions)
        : transformPivotFormulaReferences(slot.program, change.transform, budget);
    return {formula: slot.formula, program};
  });
  return decodeDocumentPivotRuleFormulas(ownData({scope: decoded.scope, slots}), next, condition, budget);
}
