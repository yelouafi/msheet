import type {CellCoord} from "@msheet/core/types";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {projectBoundConditionalFormatRule} from "./project-bound-conditional-format-rule";
import {projectCopiedValidationRule} from "./project-copied-validation-rule";
import type {RectBounds} from "@msheet/core/bounds";
import type {AuthoredConditionalFormatRule, AuthoredDataValidationRule} from "../model/workbook";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {getCopyRangeGeometry} from "./copy-range-geometry";
import {getCopiedRuleRanges} from "./range-transfer-coverage";
import {copyValidationRule, retainValidationRuleOutside} from "./copy-validation-rule";
import {copyConditionalFormatRule, retainConditionalFormatRuleOutside} from "./copy-conditional-format-rule";

type Sheet = {
  readonly id: string; readonly name: string; readonly rows: number; readonly cols: number;
  readonly dataValidationRules?: readonly Immutable<AuthoredDataValidationRule>[];
  readonly conditionalFormats?: readonly Immutable<AuthoredConditionalFormatRule>[];
};

/** Prepare both range-owned rule collections from the original source snapshot.
 * occupiedIds includes every workbook rule, including owners overwritten here.
 * The returned cursor is provisional until the enclosing command publishes. */
export function copyRangeRules(source: Sheet, destination: Sheet, bounds: Immutable<RectBounds>, start: Readonly<CellCoord>,
  nextRule: number, occupiedIds: Iterable<string>, budget: CalculationBudget,
  options: {readonly skipOccupiedIds?: boolean; readonly deferFormulaProjection?: boolean} = {},
  registry?: FormulaFunctionRegistryReadView) {
  const geometry = getCopyRangeGeometry(source, destination, bounds, start);
  if (!Number.isSafeInteger(nextRule) || nextRule < 1) throw new TypeError("Invalid range-copy rule cursor.");
  const occupied = new Set<string>();
  for (const id of occupiedIds) {
    budget.charge("maxExpressionSteps", 1);
    if (!id) throw new TypeError("Invalid occupied rule identity.");
    budget.charge("maxMaterializedCells", 1);
    occupied.add(id);
  }
  const overwritten = {topLeft: geometry.start, bottomRight: geometry.end};
  function transfer<T extends Immutable<AuthoredDataValidationRule> | Immutable<AuthoredConditionalFormatRule>>(
    originals: readonly T[], targets: readonly T[], retain: (rule: T) => T | null, copy: (rule: T, id: string) => T | null,
    eligible: (rule: T) => boolean = () => true,
  ): readonly T[] {
    const result: T[] = [];
    for (const rule of targets) {
      budget.charge("maxExpressionSteps", 1);
      const retained = retain(rule);
      if (retained) { budget.charge("maxMaterializedCells", 1); result.push(retained); }
    }
    for (const rule of originals) {
      budget.charge("maxExpressionSteps", 1);
      if (!eligible(rule) || !getCopiedRuleRanges(rule.ranges, source, destination, bounds, start, budget).length) continue;
      if (!occupied.has(rule.id)) throw new TypeError("Copied rule is absent from the occupied identity catalog.");
      while (options.skipOccupiedIds && occupied.has(`rule-${nextRule}`)) {
        budget.charge("maxExpressionSteps", 1);
        if (!Number.isSafeInteger(nextRule + 1)) throw new RangeError("Range-copy rule identity space exhausted.");
        nextRule++;
      }
      if (!Number.isSafeInteger(nextRule + 1)) throw new RangeError("Range-copy rule identity space exhausted.");
      const id = `rule-${nextRule}`;
      if (occupied.has(id)) throw new TypeError("Range-copy rule allocator collides with an existing owner.");
      const copied = copy(rule, id);
      if (!copied) throw new TypeError("Eligible copied rule lost its coverage.");
      budget.charge("maxMaterializedCells", 1);
      result.push(copied);
      nextRule++;
    }
    return result;
  }
  const dataValidationRules = transfer(source.dataValidationRules ?? [], destination.dataValidationRules ?? [],
    rule => retainValidationRuleOutside(rule, destination, overwritten, budget),
    (rule, id) => {
      const copied = copyValidationRule(rule, id, source, destination, bounds, start, budget, options.deferFormulaProjection);
      return copied && !options.deferFormulaProjection ? projectCopiedValidationRule(copied, budget, registry) : copied;
    });
  const conditionalFormats = transfer(source.conditionalFormats ?? [], destination.conditionalFormats ?? [],
    rule => retainConditionalFormatRuleOutside(rule, destination, overwritten, budget),
    (rule, id) => copyConditionalFormatRule(rule, id, source, destination, bounds, start, budget, options.deferFormulaProjection), rule => !rule.scope);
  return ownData({dataValidationRules, conditionalFormats: options.deferFormulaProjection ? conditionalFormats
    : conditionalFormats.map(rule => projectBoundConditionalFormatRule(rule, budget, registry)), nextRule});
}
