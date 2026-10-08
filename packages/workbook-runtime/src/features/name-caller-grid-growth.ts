import type { NameFormulaBinding } from "../model/name-formula-binding";
import type { StructuralFormulaBinding } from "../model/rule-formula-binding";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { decodeDocumentFormulaBindings } from "./document-formula-binding";
import { copyStructuralFormulaBinding } from "./structural-formula-bindings";

type Grid = {readonly rows: number; readonly cols: number};

/** Extend one existing caller sheet without moving references. New cells copy
 * the resolved nearest edge history; existing programs remain unchanged.
 * Rows extend first, then columns, covering the new corner exactly once. */
export function growNameCallerBindings(owner: Immutable<NameFormulaBinding>, previous: Grid, next: Grid, budget: CalculationBudget) {
  if (![previous.rows, previous.cols, next.rows, next.cols].every(size => Number.isSafeInteger(size) && size > 0 && size < Number.MAX_SAFE_INTEGER)
    || next.rows < previous.rows || next.cols < previous.cols) throw new TypeError("Invalid named caller grid growth.");
  decodeDocumentFormulaBindings(owner.bindings, owner.callerSheetId,
    [{start: {row: 0, col: 0}, end: {row: previous.rows - 1, col: previous.cols - 1}}], previous, budget);
  if (next.rows === previous.rows && next.cols === previous.cols) return owner;
  let bindings = owner.bindings;
  for (const axis of ["row", "col"] as const) {
    const size = axis === "row" ? previous.rows : previous.cols;
    const nextSize = axis === "row" ? next.rows : next.cols;
    if (size === nextSize) continue;
    const expanded: Immutable<StructuralFormulaBinding>[] = [...bindings];
    budget.charge("maxMaterializedCells", bindings.length);
    for (const binding of bindings) {
      budget.charge("maxCellReads", 1);
      if (binding.range.start[axis] > size - 1 || binding.range.end[axis] < size - 1) continue;
      expanded.push(copyStructuralFormulaBinding(binding, {
        start: {...binding.range.start, [axis]: size}, end: {...binding.range.end, [axis]: nextSize - 1},
      }, axis, size - 1, budget));
    }
    bindings = expanded;
  }
  return ownData({callerSheetId: owner.callerSheetId, bindings});
}
