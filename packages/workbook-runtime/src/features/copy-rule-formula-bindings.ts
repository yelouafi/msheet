import type {CellCoord} from "@msheet/core/types";
import type {RectBounds} from "@msheet/core/bounds";
import {ownData, type Immutable} from "../internal/owned-data";
import type {RuleFormulaBindingSlot, StructuralFormulaBinding} from "../model/rule-formula-binding";
import type {CalculationBudget} from "../model/calculation-limits";
import {getCopiedRuleRanges} from "./range-transfer-coverage";
import {getCopyRangeGeometry} from "./copy-range-geometry";
type Grid = {readonly rows: number; readonly cols: number};

/** Copy each covered historical program, then apply the final displacement.
 * Slot labels and historical anchors stay intact. Cross-sheet host rebinding
 * is a separate participant; this function only owns coordinate translation. */
export function copyRuleFormulaBindings(slots: readonly Immutable<RuleFormulaBindingSlot>[], source: Grid, destination: Grid,
  bounds: Immutable<RectBounds>, start: Readonly<CellCoord>, budget: CalculationBudget) {
  const geometry = getCopyRangeGeometry(source, destination, bounds, start);
  const rowOffset = start.row - geometry.from.row, colOffset = start.col - geometry.from.col;
  const result: RuleFormulaBindingSlot[] = [];
  for (const slot of slots) {
    budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1);
    const bindings: Immutable<StructuralFormulaBinding>[] = [];
    for (const binding of slot.bindings) {
      const ranges = getCopiedRuleRanges([binding.range], source, destination, bounds, start, budget);
      for (const range of ranges) {
        budget.charge("maxMaterializedCells", binding.transforms.length + 3);
        const transforms = [...binding.transforms];
        if (rowOffset) transforms.push({kind: "translate", axis: "row", sourceStart: range.start.row - rowOffset, destinationStart: range.start.row});
        if (colOffset) transforms.push({kind: "translate", axis: "col", sourceStart: range.start.col - colOffset, destinationStart: range.start.col});
        bindings.push({...binding, range, transforms});
      }
    }
    result.push({formula: slot.formula, bindings});
  }
  return ownData(result);
}
