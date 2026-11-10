import {canonicalizeRuleFormulaBindings, canCollapseRuleFormulaBindings} from "./canonical-rule-formula-bindings";
import type { GeneratedReferenceRegion } from "../model/generated-reference-region";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {projectValidationFormulaLabels} from "./project-validation-formula-labels";
import type { SelectionRange } from "@msheet/core/types";
import { normalizeBounds } from "@msheet/core/bounds";
import type { AuthoredDataValidationRule } from "../model/workbook";
import type { RuleFormulaBindingSlot } from "../model/rule-formula-binding";
import { referenceAxisSplice, type AxisSplice } from "../internal/axis-splice";
import { ownData, type Immutable } from "../internal/owned-data";
import { unionRuleRanges } from "../internal/row-range-permutation";
import { projectStructuralRange, projectWorksheetRuleAnchor } from "../internal/structural-range";
import type { CalculationBudget } from "../model/calculation-limits";
import { prepareStructuralValidationSources } from "./structural-validation-sources";
import { collectRuleFormulas } from "./document-rule-formula-slots";
import { extendStructuralFormulaBindings, prepareStructuralFormulaBindings } from "./structural-formula-bindings";

/** Coverage, operand programs and list references settle together under the
 * original rule identity and order. No feature receives workbook mutation access. */
export function prepareStructuralValidationRules(current: readonly Immutable<AuthoredDataValidationRule>[] | undefined,
  host: {readonly id: string; readonly name: string}, target: {readonly id: string; readonly name: string},
  axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget, generatedRegions?: readonly GeneratedReferenceRegion[], registry?: FormulaFunctionRegistryReadView) {
  const sources = prepareStructuralValidationSources(current, target.id, axis, splice, budget);
  if (!sources) return sources;
  splice = referenceAxisSplice(splice, axis);
  const result: Immutable<AuthoredDataValidationRule>[] = [];
  for (const rule of sources) {
    budget.charge("maxCellReads", 1);
    const formulas = collectRuleFormulas({family: "validation", value: rule.condition}, budget);
    const slots: Immutable<RuleFormulaBindingSlot>[] = [];
    const condition = rule.condition;
    const anchor = (condition.kind === "number" || condition.kind === "customFormula" ? condition.formulaAnchor : undefined)
      ?? normalizeBounds(rule.ranges[0]).topLeft;
    for (const formula of formulas) {
      budget.charge("maxDependencyEdges", rule.formulaBindings?.length ?? 0);
      const previous = rule.formulaBindings?.find(slot => slot.formula === formula);
      if (rule.formulaBindings && !previous) throw new TypeError("Missing validation formula slot.");
      const bindings = previous ? extendStructuralFormulaBindings(previous.bindings, target, axis, splice, budget, generatedRegions)
        : prepareStructuralFormulaBindings({formula, anchor, host, target}, rule.ranges, axis, splice, budget, generatedRegions);
      budget.charge("maxMaterializedCells", 1);
      slots.push({formula, bindings: canonicalizeRuleFormulaBindings(bindings, host, axis, budget, registry)});
    }
    const coverage: SelectionRange[] = [];
    if (slots.length) {
      for (const binding of slots[0].bindings) {
        budget.charge("maxMaterializedCells", 1);
        coverage.push({start: {...binding.range.start}, end: {...binding.range.end}});
      }
    } else for (const range of rule.ranges) {
      budget.charge("maxCellReads", 1);
      const moved = host.id === target.id ? projectStructuralRange(range, axis, splice, "worksheet") : range;
      if (!moved) continue;
      budget.charge("maxMaterializedCells", 1);
      coverage.push({start: {...moved.start}, end: {...moved.end}});
    }
    const ranges = unionRuleRanges(coverage, budget);
    if (!ranges.length) continue;
    budget.charge("maxMaterializedCells", 1);
    if (slots.length && (condition.kind === "number" || condition.kind === "customFormula")) {
      const projected = host.id === target.id ? projectWorksheetRuleAnchor(anchor, rule.ranges, axis, splice) : anchor;
      budget.charge("maxCellReads", ranges.length);
      const covered = projected && ranges.some(range => projected.row >= range.start.row && projected.row <= range.end.row
        && projected.col >= range.start.col && projected.col <= range.end.col);
      const formulaAnchor = covered ? projected : ranges[0].start;
      const projectedLabels = projectValidationFormulaLabels(condition, slots, formulaAnchor, budget, registry);
      result.push(ownData({...rule, ranges, ...projectedLabels,
        formulaBindings: canCollapseRuleFormulaBindings(projectedLabels.formulaBindings, host, formulaAnchor, budget)
          ? undefined : projectedLabels.formulaBindings}));
    } else result.push(ownData({...rule, ranges, ...(slots.length ? {formulaBindings: slots} : {})}));
  }
  return ownData(result);
}
