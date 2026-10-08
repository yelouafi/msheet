import type { CellCoord, ConditionalFormatCondition, ConditionalFormatPivotScope } from "@msheet/core/types";
import { equalData } from "../internal/equal-data";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import type { PivotRuleFormulas } from "../model/pivot-rule-formulas";
import { collectRuleFormulas } from "./document-rule-formula-slots";
import { decodeDocumentPivotRuleFormulas } from "./document-pivot-rule-formulas";
import { createPivotFormulaProgram } from "./pivot-formula-program";

type Definition = {
  readonly scope: Immutable<ConditionalFormatPivotScope>;
  readonly condition: Immutable<ConditionalFormatCondition>;
  readonly formulaAnchor: Immutable<CellCoord>;
};
type Placement = {readonly sheetId: string; readonly sheetName: string; readonly anchor: Immutable<CellCoord>};

/** Root supplies the previously resolved report owner and the new owner. Preserve
 * surviving operand histories only when the authored coordinate/scope basis is
 * unchanged. Empty measure results do not retire formula history. */
export function updatePivotRuleFormulas(previous: {
  readonly definition: Definition; readonly placement: Placement; readonly formulas: Immutable<PivotRuleFormulas>;
} | undefined, next: {readonly definition: Definition; readonly placement: Placement}, budget: CalculationBudget) {
  const prior = previous && decodeDocumentPivotRuleFormulas(previous.formulas,
    {...previous.placement, scope: previous.definition.scope}, previous.definition.condition, budget);
  // Placement changes must be composed by the report-movement participant first;
  // this operation edits definitions and cannot implicitly move a retained basis.
  const preserve = prior && equalData(previous!.definition.scope, next.definition.scope)
    && equalData(previous!.definition.formulaAnchor, next.definition.formulaAnchor);
  if (preserve && !equalData(previous!.placement, next.placement))
    throw new TypeError("Pivot formula placement must be synchronized before editing its rule.");
  const formulas = collectRuleFormulas({family: "conditionalFormat", value: next.definition.condition}, budget);
  budget.charge("maxMaterializedCells", formulas.length + (prior?.slots.length ?? 0));
  const retained = new Map(preserve ? prior.slots.map(slot => [slot.formula, slot.program]) : []);
  const host = {id: next.placement.sheetId, name: next.placement.sheetName};
  const result = ownData<PivotRuleFormulas>({scope: next.definition.scope, slots: formulas.map(formula => ({formula,
    program: retained.get(formula) ?? createPivotFormulaProgram({formula, formulaAnchor: next.definition.formulaAnchor,
      reportAnchor: next.placement.anchor, host}, budget),
  }))});
  // Validate scope identity and complete slots, including formula-free conditions.
  return decodeDocumentPivotRuleFormulas(result, {...next.placement, scope: next.definition.scope}, next.definition.condition, budget);
}
