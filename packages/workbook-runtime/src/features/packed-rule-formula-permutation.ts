import type {CellRange} from "@msheet/core/types";
import type {CalculationBudget} from "../model/calculation-limits";
import type {RuleFormulaBindingSlot, StructuralFormulaBinding} from "../model/rule-formula-binding";
import {ownData, type Immutable} from "../internal/owned-data";

export interface PackedRuleAxis {
  readonly runs: readonly {readonly start: number; readonly end: number}[];
  find(index: number): number;
  at(index: number): number | undefined;
  readonly origin: number;
}

/** Permute formula programs across two-dimensional packed transfers. Seek to
 * intersecting runs, then visit only their Cartesian product, never grid cells. */
export function* packedRuleRangePieces(ranges: readonly Immutable<CellRange>[], rows: PackedRuleAxis, cols: PackedRuleAxis,
  budget: CalculationBudget) {
  for (const range of ranges) {
    budget.charge("maxCellReads", 1);
    for (let r = rows.find(range.start.row); r < rows.runs.length && rows.runs[r].start <= range.end.row; r++) {
      budget.charge("maxExpressionSteps", 1);
      const rowRun = rows.runs[r];
      for (let c = cols.find(range.start.col); c < cols.runs.length && cols.runs[c].start <= range.end.col; c++) {
        const colRun = cols.runs[c];
        budget.charge("maxMaterializedCells", 1);
        const rowOffset = rows.origin + rows.at(rowRun.start)! - rowRun.start;
        const colOffset = cols.origin + cols.at(colRun.start)! - colRun.start;
        yield {range: {
          start: {row: Math.max(range.start.row, rowRun.start) + rowOffset, col: Math.max(range.start.col, colRun.start) + colOffset},
          end: {row: Math.min(range.end.row, rowRun.end) + rowOffset, col: Math.min(range.end.col, colRun.end) + colOffset},
        }, rowStart: rowRun.start, colStart: colRun.start, rowOffset, colOffset};
      }
    }
  }
}

/** Preserve every historical program and defer each piece's displacement until paste.
 * Absolute references stay absolute; relative offsets follow destination cells,
 * including references into hidden lanes or outside the copied selection. */
export function preparePackedRuleFormulaPermutation(slots: readonly Immutable<RuleFormulaBindingSlot>[],
  rows: PackedRuleAxis, cols: PackedRuleAxis, budget: CalculationBudget) {
  return ownData(slots.map(slot => {
    budget.charge("maxMaterializedCells", 1);
    const bindings: Immutable<StructuralFormulaBinding>[] = [];
    for (const binding of slot.bindings) {
      for (const piece of packedRuleRangePieces([binding.range], rows, cols, budget)) {
        budget.charge("maxMaterializedCells", binding.transforms.length + 3);
        const transforms = [...binding.transforms];
        if (piece.rowOffset) transforms.push({kind: "translate", deferred: true, axis: "row", sourceStart: piece.rowStart, destinationStart: piece.rowStart + piece.rowOffset});
        if (piece.colOffset) transforms.push({kind: "translate", deferred: true, axis: "col", sourceStart: piece.colStart, destinationStart: piece.colStart + piece.colOffset});
        bindings.push({...binding, range: piece.range, transforms});
      }
    }
    return {formula: slot.formula, bindings};
  }));
}
