import {requireFiniteRuleEnumeration} from "./rule-enumeration-limit";
import {isCellCoordinate} from "@msheet/core/cell-address";
import type { CellRange, SelectionRange } from "@msheet/core/types";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula-language";
import type { StructuralFormulaBinding } from "../model/rule-formula-binding";
import type { CellShift } from "../internal/cell-shift";
import { ownData, type Immutable } from "../internal/owned-data";
import { unionRuleRanges } from "../internal/row-range-permutation";
import type { CalculationBudget } from "../model/calculation-limits";
import { inheritInsertedFormulaBindings, readStructuralFormulaBinding } from "./structural-formula-bindings";
type Basis = StructuralFormulaBinding["basis"];

/** A captured copy is detached from grid movement. Retain its historical program
 * and validate every captured instance before the insertion can be published. */
export function shiftCapturedFormulaBindingReferences(current: readonly Immutable<StructuralFormulaBinding>[],
  target: Basis["target"], shift: CellShift, budget: CalculationBudget, registry?: FormulaFunctionRegistryReadView) {
  return ownData(current.map(binding => {
    budget.charge("maxMaterializedCells", binding.transforms.length + 2);
    const next: StructuralFormulaBinding = {...binding, transforms: [...binding.transforms, {
      kind: "structural", relocate: false, axis: shift.axis, target: {id: target.id, name: target.name},
      sourceStart: binding.range.start[shift.axis], destinationStart: binding.range.start[shift.axis],
      lane: {start: shift.orthogonalStart, end: shift.orthogonalEnd},
      splice: {kind: shift.kind, size: shift.size, index: shift.index, count: shift.count},
    }]};
    requireFiniteRuleEnumeration(binding.range);
    for (let row = binding.range.start.row; row <= binding.range.end.row; row++)
      for (let col = binding.range.start.col; col <= binding.range.end.col; col++) {
        budget.charge("maxCellReads", 1);
        readStructuralFormulaBinding(next, {row, col}, budget, registry);
      }
    return next;
  }));
}

/** Keep original instance programs. Only host displacement partitions coverage;
 * the ordered reference transform is evaluated at each caller when needed. */
export function prepareCellShiftFormulaBindings(basis: Basis, ranges: readonly Immutable<CellRange>[],
  shift: CellShift, budget: CalculationBudget) {
  budget.charge("maxMaterializedCells", ranges.length);
  const coverage = unionRuleRanges(ranges.map(range => {
    if (range.sheet !== undefined) throw new TypeError("Cell shift formula coverage must be local.");
    return {start: {...range.start}, end: {...range.end}};
  }), budget);
  return extendCellShiftFormulaBindings(coverage.map(range => ({range, basis, transforms: []})), basis.target, shift, budget);
}

export function extendCellShiftFormulaBindings(current: readonly Immutable<StructuralFormulaBinding>[],
  target: Basis["target"], shift: CellShift, budget: CalculationBudget) {
  const axis = shift.axis, other = axis === "row" ? "col" : "row";
  const result: StructuralFormulaBinding[] = [], laneCoverage: SelectionRange[] = [];
  const common = ownData({kind: "structural" as const, axis, target: {id: target.id, name: target.name}, lane: {start: shift.orthogonalStart, end: shift.orthogonalEnd},
    splice: {kind: shift.kind, size: shift.size, index: shift.index, count: shift.count}});
  for (const binding of current) {
    budget.charge("maxCellReads", 1);
    const hostMoves = binding.basis.host.id === target.id, range = binding.range;
    for (const point of [range.start, range.end]) if (!isCellCoordinate(point.row, point.col))
      throw new TypeError("Invalid cell shift formula coverage.");
    if (range.start.row > range.end.row || range.start.col > range.end.col) throw new TypeError("Invalid cell shift formula coverage.");
    if (hostMoves) {
      const start = Math.max(range.start[other], shift.orthogonalStart), end = Math.min(range.end[other], shift.orthogonalEnd);
      if (start <= end) {
        budget.charge("maxMaterializedCells", 1);
        laneCoverage.push({start: {...range.start, [other]: start}, end: {...range.end, [other]: end}});
      }
    }
    const cuts = (dimension: "row" | "col", boundaries: readonly number[]) => {
      const values = [range.start[dimension], range.end[dimension] + 1];
      if (hostMoves) for (const boundary of boundaries)
        if (boundary > range.start[dimension] && boundary <= range.end[dimension]) values.push(boundary);
      return [...new Set(values)].sort((a, b) => a - b);
    };
    const along = cuts(axis, [shift.index, shift.kind === "delete" ? shift.index + shift.count : shift.size - shift.count]);
    const across = cuts(other, [shift.orthogonalStart, shift.orthogonalEnd + 1]);
    for (let i = 0; i + 1 < along.length; i++) for (let j = 0; j + 1 < across.length; j++) {
      budget.charge("maxCellReads", 1);
      const source = {start: {...range.start, [axis]: along[i], [other]: across[j]},
        end: {...range.end, [axis]: along[i + 1] - 1, [other]: across[j + 1] - 1}};
      const start = hostMoves ? shift.mapCoordinate(source.start) : source.start;
      const end = hostMoves ? shift.mapCoordinate(source.end) : source.end;
      if (!start && !end) continue;
      if (!start || !end || end.row - start.row !== source.end.row - source.start.row
        || end.col - start.col !== source.end.col - source.start.col) throw new TypeError("Non-affine cell shift formula partition.");
      budget.charge("maxMaterializedCells", binding.transforms.length + 2);
      result.push({basis: binding.basis, range: {start, end}, transforms: [...binding.transforms,
        {...common, sourceStart: source.start[axis], destinationStart: start[axis]}]});
    }
  }
  return inheritInsertedFormulaBindings(result, unionRuleRanges(laneCoverage, budget), target, axis, shift, budget, true);
}
