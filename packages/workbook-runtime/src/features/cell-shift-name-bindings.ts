import { getNamedRangeScope } from "@msheet/core/named-ranges";
import type { AuthoredName } from "../model/workbook";
import type { NameFormulaBinding } from "../model/name-formula-binding";
import type { StructuralFormulaBinding } from "../model/rule-formula-binding";
import type { CellShift } from "../internal/cell-shift";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { prepareCellShiftFormulaBindings, extendCellShiftFormulaBindings } from "./cell-shift-formula-bindings";
import { copyStructuralFormulaBinding } from "./structural-formula-bindings";
type Sheet = {readonly id: string; readonly name: string; readonly gridRows: number; readonly gridCols: number};

/** Names cover every caller, including newly empty fixed-grid tail cells.
 * Boundary callers inherit resolved surviving history; if the entire lane is
 * replaced, its new callers start from the projected authoring definition. */
export function prepareCellShiftNameBindings(name: Immutable<AuthoredName>, projected: Immutable<AuthoredName>,
  sheets: Readonly<Record<string, Sheet>>, target: Sheet, shift: CellShift, budget: CalculationBudget) {
  if (name.refersTo === undefined || projected.refersTo === undefined || name.referenceError) throw new TypeError("Expected a formula name.");
  const scope = getNamedRangeScope(name), result: NameFormulaBinding[] = [];
  const seen = new Set<string>();
  if (name.formulaBindings) for (const owner of name.formulaBindings) {
    budget.charge("maxCellReads", 1);
    if (seen.has(owner.callerSheetId) || !Object.hasOwn(sheets, owner.callerSheetId)) throw new TypeError("Invalid named-formula caller owner.");
    seen.add(owner.callerSheetId);
  }
  for (const caller of Object.values(sheets)) {
    budget.charge("maxMaterializedCells", 1);
    const reference = scope.kind === "worksheet" ? sheets[scope.sheetId] : caller;
    if (!reference) throw new TypeError("Missing named-formula reference worksheet.");
    const host = {id: caller.id, name: caller.name}, referenceHost = {id: reference.id, name: reference.name};
    const previous = name.formulaBindings?.find(owner => owner.callerSheetId === caller.id);
    budget.charge("maxCellReads", name.formulaBindings?.length ?? 0);
    if (name.formulaBindings && !previous) throw new TypeError("Missing named-formula caller owner.");
    if (previous) for (const binding of previous.bindings) {
      budget.charge("maxCellReads", 1);
      if (binding.basis.host.id !== caller.id) throw new TypeError("Named-formula caller ownership mismatch.");
    }
    const current = previous ? extendCellShiftFormulaBindings(previous.bindings, target, shift, budget)
      : prepareCellShiftFormulaBindings({formula: name.refersTo, anchor: name.baseCell ?? name.start, host, referenceHost,
        target: {id: target.id, name: target.name}}, [{start: {row: 0, col: 0}, end: {row: caller.gridRows - 1, col: caller.gridCols - 1}}], shift, budget);
    const bindings: Immutable<StructuralFormulaBinding>[] = [...current];
    budget.charge("maxMaterializedCells", current.length);
    if (caller.id === target.id && (shift.kind === "delete" || shift.index === 0)) {
      const axis = shift.axis, other = axis === "row" ? "col" : "row";
      const start = shift.kind === "delete" ? shift.size - shift.count : 0, end = start + shift.count - 1;
      const donor = shift.kind === "delete" ? start - 1 : shift.count;
      if (shift.count === shift.size) {
        budget.charge("maxMaterializedCells", 1);
        bindings.push({range: {start: {row: 0, col: 0, [axis]: start, [other]: shift.orthogonalStart},
          end: {row: 0, col: 0, [axis]: end, [other]: shift.orthogonalEnd}},
          basis: {formula: projected.refersTo, anchor: projected.baseCell ?? projected.start, host, referenceHost,
            target: {id: target.id, name: target.name}}, transforms: []});
      } else for (const binding of current) {
        budget.charge("maxCellReads", 1);
        const first = Math.max(binding.range.start[other], shift.orthogonalStart), last = Math.min(binding.range.end[other], shift.orthogonalEnd);
        if (first > last || donor < binding.range.start[axis] || donor > binding.range.end[axis]) continue;
        bindings.push(copyStructuralFormulaBinding(binding, {start: {...binding.range.start, [axis]: start, [other]: first},
          end: {...binding.range.end, [axis]: end, [other]: last}}, axis, donor, budget));
      }
    }
    result.push({callerSheetId: caller.id, bindings});
  }
  return ownData(result);
}
