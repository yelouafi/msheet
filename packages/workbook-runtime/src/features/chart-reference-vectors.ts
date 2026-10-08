import type { ChartRangeReference } from "../model/chart";
import type { WorkbookReferenceArea, WorkbookReferenceCells, WorkbookCellSnapshot } from "../model/reference-read";
import { ownData, type Immutable } from "../internal/owned-data";
import { isNumericValue, numericToApproxNumber } from "@msheet/core/numeric";
import { restoreValue } from "../model/value";
import { CalculationLimitError, type CalculationBudget, type CalculationLimits } from "../model/calculation-limits";

export interface ChartReferencePoint {
  readonly index: number;
  readonly sheetId: string | null;
  readonly row: number | null;
  readonly col: number | null;
  readonly cell: WorkbookCellSnapshot | null;
  readonly numericValue: number | null;
}

/** Missing semantic samples have no worksheet coordinate. */
export function chartPointCell(point: Immutable<ChartReferencePoint>) {
  if (point.sheetId === null && point.row === null && point.col === null) return null;
  if (point.sheetId === null || point.row === null || point.col === null) throw new TypeError("Incomplete chart sample coordinate.");
  return {sheetId: point.sheetId, row: point.row, col: point.col, cell: point.cell};
}

/** Private series-input stage over decoded reference definitions. Preserve source positions before visibility and
 * X/Y/category alignment. Each area must be one-dimensional; concatenation uses
 * authored area order and includes blanks, errors, and repeated references. */
export function readChartReferenceVectors(references: readonly Immutable<ChartRangeReference>[], limits: CalculationLimits,
  budget: CalculationBudget, read: (areas: readonly WorkbookReferenceArea[]) => readonly Immutable<WorkbookReferenceCells>[]) {
  const areas: WorkbookReferenceArea[] = [], groups: {first: number; count: number}[] = [];
  let remaining = limits.maxArrayCells;
  budget.charge("maxMaterializedCells", references.length);
  for (const reference of references) {
    const source = reference.areas ?? [reference.range!], first = areas.length;
    budget.charge("maxMaterializedCells", source.length);
    for (const range of source) {
      budget.charge("maxDependencyEdges", 1);
      const top = Math.min(range.start.row, range.end.row), bottom = Math.max(range.start.row, range.end.row);
      const left = Math.min(range.start.col, range.end.col), right = Math.max(range.start.col, range.end.col);
      if (top !== bottom && left !== right) throw new TypeError("Chart vector areas must be one-dimensional.");
      const length = bottom - top + right - left + 1;
      if (!Number.isSafeInteger(length) || length < 1 || length > remaining) throw new CalculationLimitError("maxArrayCells");
      remaining -= length;
      budget.charge("maxMaterializedCells", length);
      areas.push({sheetId: reference.sheetId, range: {start: {row: top, col: left}, end: {row: bottom, col: right}}});
    }
    groups.push({first, count: source.length});
  }
  const captured = read(ownData(areas));
  if (captured.length !== areas.length) throw new TypeError("Incomplete chart reference read.");
  return ownData(groups.map(group => {
    const points: ChartReferencePoint[] = [];
    for (let offset = 0; offset < group.count; offset++) {
      const area = captured[group.first + offset], expected = areas[group.first + offset];
      const width = expected.range.end.col - expected.range.start.col + 1;
      const length = (expected.range.end.row - expected.range.start.row + 1) * width;
      if (area.sheetId !== expected.sheetId || area.cells.length !== length) throw new TypeError("Misaligned chart reference read.");
      for (let i = 0; i < length; i++) {
        budget.charge("maxCellReads", 1);
        const entry = area.cells[i], row = expected.range.start.row + Math.floor(i / width), col = expected.range.start.col + i % width;
        if (entry.row !== row || entry.col !== col) throw new TypeError("Misaligned chart reference cell.");
        const value = entry.cell ? restoreValue(entry.cell.value) : null;
        points.push({index: points.length, sheetId: area.sheetId, row, col, cell: entry.cell,
          numericValue: isNumericValue(value) ? numericToApproxNumber(value) : null});
      }
    }
    return points;
  }));
}
