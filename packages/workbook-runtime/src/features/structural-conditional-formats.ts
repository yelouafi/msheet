import {canonicalizeRuleFormulaBindings, canCollapseRuleFormulaBindings} from "./canonical-rule-formula-bindings";
import { projectStructuralPivotFormulaCoordinate } from "./structural-pivot-formula-coordinate";
import type { GeneratedReferenceRegion } from "../model/generated-reference-region";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import { projectConditionalFormatFormulaLabels } from "./project-conditional-format-formula-labels";
import { projectPivotRuleFormulaLabels } from "./project-pivot-rule-formula-labels";
import type { AuthoredPivot } from "../model/workbook";
import { transformPivotRuleFormulas } from "./transform-pivot-rule-formulas";
import { updatePivotRuleFormulas } from "./update-pivot-rule-formulas";
import { getPivotThresholdFormulaPlacement } from "./pivot-formula-program";
import { projectStructuralPivotAnchor } from "./structural-pivot-anchors";
import type { SelectionRange } from "@msheet/core/types";
import { normalizeBounds } from "@msheet/core/bounds";
import type { AuthoredConditionalFormatRule } from "../model/workbook";
import type { RuleFormulaBindingSlot } from "../model/rule-formula-binding";
import { referenceAxisSplice, type AxisSplice } from "../internal/axis-splice";
import { ownData, type Immutable } from "../internal/owned-data";
import { unionRuleRanges } from "../internal/row-range-permutation";
import { projectStructuralRange, projectWorksheetRuleAnchor } from "../internal/structural-range";
import type { CalculationBudget } from "../model/calculation-limits";
import { collectRuleFormulas } from "./document-rule-formula-slots";
import { extendStructuralFormulaBindings, prepareStructuralFormulaBindings } from "./structural-formula-bindings";

/** Preserve one logical conditional-format rule and statistical population.
 * Pivot semantic coverage must be settled by the Pivot structural participant. */
export function prepareStructuralConditionalFormats(current: readonly Immutable<AuthoredConditionalFormatRule>[] | undefined,
  host: {readonly id: string; readonly name: string}, target: {readonly id: string; readonly name: string},
  axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget, pivotContext?: {
    readonly pivots: Readonly<Record<string, Immutable<Pick<AuthoredPivot, "sheetId" | "anchor">>>>;
    readonly generatedRegions: readonly GeneratedReferenceRegion[];
  }, registry?: FormulaFunctionRegistryReadView) {
  if (!current) return current;
  splice = referenceAxisSplice(splice, axis);
  const result: Immutable<AuthoredConditionalFormatRule>[] = [];
  for (const rule of current) {
    budget.charge("maxCellReads", 1);
    const formulas = collectRuleFormulas({family: "conditionalFormat", value: rule.condition}, budget);
    if (rule.scope) {
      if (rule.formulaBindings) throw new TypeError("Scoped Pivot rules cannot use ordinary formula bindings.");
      if (formulas.length) {
        const pivot = pivotContext?.pivots[rule.scope.pivotTableId];
        const anchor = rule.formulaAnchor ?? rule.ranges[0]?.start ?? pivot?.anchor;
        if (!pivotContext || !pivot || pivot.sheetId !== host.id || !anchor)
          throw new TypeError("Structural Pivot conditional-format formula bases are not settled.");
        const previous = {scope: rule.scope, sheetId: host.id, sheetName: host.name, anchor: pivot.anchor};
        const next = {...previous, anchor: host.id === target.id ? projectStructuralPivotAnchor(pivot.anchor, axis, splice) : pivot.anchor};
        const initial = rule.pivotFormulas ?? updatePivotRuleFormulas(undefined,
          {definition: {scope: rule.scope, condition: rule.condition, formulaAnchor: anchor}, placement: previous}, budget);
        const pivotFormulas = transformPivotRuleFormulas(initial, rule.condition, previous, next,
          {kind: "structural", target, axis, splice, generatedRegions: pivotContext.generatedRegions}, budget);
        const formulaAnchor = getPivotThresholdFormulaPlacement(pivotFormulas.slots[0].program, budget).cell;
        result.push(ownData({...rule, ranges: [], formulaAnchor,
          ...projectPivotRuleFormulaLabels(rule.condition, pivotFormulas, budget, registry)}));
        continue;
      }
      // Coverage is derived from result membership, not surviving worksheet
      // cells. Keep the semantic owner even when all old coverage is deleted.
      budget.charge("maxMaterializedCells", 1);
      let formulaAnchor = rule.formulaAnchor;
      if (formulaAnchor && host.id === target.id) {
        formulaAnchor = projectStructuralPivotFormulaCoordinate(formulaAnchor, axis, splice);
      }
      result.push(ownData({...rule, ranges: [], ...(formulaAnchor ? {formulaAnchor} : {})}));
      continue;
    }
    const slots: Immutable<RuleFormulaBindingSlot>[] = [];
    const anchor = rule.formulaAnchor ?? normalizeBounds(rule.ranges[0]).topLeft;
    for (const formula of formulas) {
      budget.charge("maxDependencyEdges", rule.formulaBindings?.length ?? 0);
      const previous = rule.formulaBindings?.find(slot => slot.formula === formula);
      if (rule.formulaBindings && !previous) throw new TypeError("Missing conditional-format formula slot.");
      const bindings = previous ? extendStructuralFormulaBindings(previous.bindings, target, axis, splice, budget, pivotContext?.generatedRegions)
        : prepareStructuralFormulaBindings({formula, anchor, host, target}, rule.ranges, axis, splice, budget, pivotContext?.generatedRegions);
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
    // Per-cell programs retain historical anchors. Rule-wide visual thresholds
    // evaluate at the surviving mapped anchor, or first covered cell if removed.
    const projected = slots.length && host.id === target.id ? projectWorksheetRuleAnchor(anchor, rule.ranges, axis, splice) : anchor;
    const covered = projected && ranges.some(range => projected.row >= range.start.row && projected.row <= range.end.row
      && projected.col >= range.start.col && projected.col <= range.end.col);
    budget.charge("maxCellReads", ranges.length);
    const formulaAnchor = covered ? projected : ranges[0].start;
    const projectedLabels = slots.length ? projectConditionalFormatFormulaLabels(rule.condition, slots, formulaAnchor, budget, registry) : undefined;
    result.push(ownData({...rule, ranges, ...(projectedLabels ? {...projectedLabels, formulaAnchor,
      formulaBindings: canCollapseRuleFormulaBindings(projectedLabels.formulaBindings, host, formulaAnchor, budget)
        ? undefined : projectedLabels.formulaBindings} : {})}));
  }
  return ownData(result);
}
