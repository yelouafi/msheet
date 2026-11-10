import {requireFiniteRuleEnumeration} from "./rule-enumeration-limit";
import type {FormulaFunctionRegistryReadView} from "@msheet/formula-language";
import {constantFormulaText} from "./constant-formula-text";
import type {RuleFormulaBindingSlot} from "../model/rule-formula-binding";
import type {Immutable} from "../internal/owned-data";
import {CalculationLimitError, type CalculationBudget} from "../model/calculation-limits";
import {readStructuralFormulaBinding} from "./structural-formula-bindings";
import {decodeDocumentFormulaBinding} from "./document-formula-binding";
import {cellShiftRuleFormulaRegions, movedRuleFormulaPair, movedRuleFormulaRegions} from "./canonical-rule-formula-bindings";
import {unionRuleRanges} from "../internal/row-range-permutation";

/** Exact semantic preflight. Eligible moves probe one instance per complete
 * endpoint region; other variable programs visit every finite covered instance.
 * Proven constant text retains endpoint checks after full geometry validation.
 * Limits reject before a large scan starts, never turn into partial validation. */
export function preflightMoveRuleBindings(slots: readonly Immutable<RuleFormulaBindingSlot>[],
  registry: FormulaFunctionRegistryReadView, budget: CalculationBudget, allowCellShifts = false) {
  let checkedInstances = 0;
  for (const slot of slots) {
    let coverage: ReturnType<typeof unionRuleRanges> | undefined;
    for (const binding of slot.bindings) {
      budget.charge("maxCellReads", 1);
      const validated = decodeDocumentFormulaBinding(binding, binding.basis.host.id,
        {rows: binding.range.end.row + 1, cols: binding.range.end.col + 1}, budget);
      const {start, end} = validated.range;
      const read = (row: number, col: number) => {
        readStructuralFormulaBinding(validated, {row, col}, budget, registry); checkedInstances++;
      };
      if (allowCellShifts && !validated.transforms.length || constantFormulaText(validated.basis.formula, budget)) {
        read(start.row, start.col);
        if (start.row !== end.row || start.col !== end.col) read(end.row, end.col);
        continue;
      }
      const pair = movedRuleFormulaPair(validated);
      const regions = pair ? movedRuleFormulaRegions(pair, validated.basis.host, budget, registry)
        : allowCellShifts ? cellShiftRuleFormulaRegions(validated, validated.basis.host, budget, registry) : null;
      if (regions) {
        for (const region of regions) read(region.start.row, region.start.col);
        continue;
      }
      // Earlier structural programs can partition a whole owner into individually
      // finite rectangles. Reuniting coverage must not admit a whole scan.
      coverage ??= unionRuleRanges(slot.bindings.map(b => ({start: {...b.range.start}, end: {...b.range.end}})), budget);
      for (const range of coverage) requireFiniteRuleEnumeration(range);
      requireFiniteRuleEnumeration(validated.range);
      const count = BigInt(end.row - start.row + 1) * BigInt(end.col - start.col + 1);
      if (count > BigInt(Number.MAX_SAFE_INTEGER)) throw new CalculationLimitError("maxCellReads");
      budget.charge("maxCellReads", Number(count));
      for (let row = start.row; row <= end.row; row++) for (let col = start.col; col <= end.col; col++) read(row, col);
    }
  }
  return {checkedInstances};
}
