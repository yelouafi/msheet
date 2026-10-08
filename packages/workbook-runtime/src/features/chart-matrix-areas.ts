import type {WorkbookReferenceArea} from "../model/reference-read";
import type {CalculationBudget} from "../model/calculation-limits";

/** Axes have already passed coordinate and total-area preflight. Coalesce only
 * adjacent ascending coordinates; gaps, reordering and repetitions remain
 * separate spans. Their Cartesian product reads exactly the selected cells. */
export function createChartMatrixAreas(sheetId: string, rows: readonly number[], columns: readonly number[], budget: CalculationBudget): WorkbookReferenceArea[] {
  function spans(axis: readonly number[]) {
    const result: {start: number; end: number}[] = [];
    for (const index of axis) {
      budget.charge("maxCellReads", 1);
      const last = result[result.length - 1];
      if (last && index === last.end + 1) last.end = index;
      else {budget.charge("maxMaterializedCells", 1); result.push({start: index, end: index});}
    }
    return result;
  }
  const rowSpans = spans(rows), columnSpans = spans(columns), areas: WorkbookReferenceArea[] = [];
  for (const row of rowSpans) for (const column of columnSpans) {
    budget.charge("maxMaterializedCells", 1);
    areas.push({sheetId, range: {start: {row: row.start, col: column.start}, end: {row: row.end, col: column.end}}});
  }
  return areas;
}
