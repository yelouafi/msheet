import type { SelectionRange } from "@msheet/core/types";
import type { PivotSource } from "../model/workbook";
import type { CellShift } from "../internal/cell-shift";
import { cellShiftAxisProjection } from "../internal/cell-shift-axis-projection";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";
import { projectCellShiftOwner } from "./cell-shift-sheet-geometry";
import { prepareStructuralPivotRange } from "./structural-pivot-range";
import { prepareStructuralPivotRegion } from "./structural-pivot-region";
type Source = Exclude<PivotSource, {kind: "table"}>;

/** Physical source ownership excludes any gap between an explicit header and
 * its records. A schema with neither headers nor records owns no worksheet rows. */
export function getCellShiftPivotSourceRanges(source: Immutable<Source>, budget: CalculationBudget): readonly Immutable<SelectionRange>[] {
  if (source.kind === "range") return [source.range];
  const ranges: Immutable<SelectionRange>[] = [];
  if (source.dataRange) {budget.charge("maxMaterializedCells", 1); ranges.push(source.dataRange);}
  if (source.headerRow !== null) {
    let first = Infinity, last = -Infinity;
    for (const field of source.fields) {
      budget.charge("maxCellReads", 1);
      first = Math.min(first, field.sourceColumn); last = Math.max(last, field.sourceColumn);
    }
    if (first === Infinity) throw new TypeError("Pivot region has no fields.");
    budget.charge("maxMaterializedCells", 1);
    ranges.push({start: {row: source.headerRow, col: first}, end: {row: source.headerRow, col: last}});
  }
  return ranges;
}

/** Project a complete source, requiring each field to keep the same physical
 * column for its header and all records. Field retirement is checked by root. */
export function prepareCellShiftPivotSource(source: Immutable<Source>, shift: CellShift,
  additions: readonly string[], budget: CalculationBudget) {
  const ranges = getCellShiftPivotSourceRanges(source, budget);
  let affected = false;
  for (const range of ranges) {
    budget.charge("maxCellReads", 1);
    if (shift.affects(range)) affected = true;
    projectCellShiftOwner(range, shift);
  }
  if (!affected) {
    if (additions.length) throw new TypeError("An unaffected Pivot source cannot acquire fields.");
    return ownData({source, removedFieldIds: []});
  }
  if (source.kind === "region" && shift.axis === "col" && ranges.length > 1) {
    for (const field of source.fields) {
      let destination: number | null | undefined;
      for (const range of ranges) {
        budget.charge("maxDependencyEdges", 1);
        const col = shift.mapCoordinate({row: range.start.row, col: field.sourceColumn})?.col ?? null;
        if (destination !== undefined && destination !== col) throw new TypeError("Cell shift would separate Pivot source headers from records.");
        destination = col;
      }
    }
  }
  const axis = cellShiftAxisProjection(shift);
  if (source.kind === "range") return prepareStructuralPivotRange(source, shift.axis, axis, additions, budget);
  if (additions.length) throw new TypeError("Explicit Pivot schemas cannot acquire implicit fields.");
  return prepareStructuralPivotRegion(source, shift.axis, axis, budget);
}
