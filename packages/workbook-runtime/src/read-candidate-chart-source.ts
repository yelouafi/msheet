import type { ChartDataOptions } from "@msheet/core/types";
import type { ChartDataSource } from "./model/chart";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import { ownData, type Immutable } from "./internal/owned-data";
import { readCandidateRangeChart } from "./read-candidate-range-chart";
import { readCandidateTableChart } from "./read-candidate-table-chart";
import { readCandidateNamedChart } from "./read-candidate-named-chart";

/** Root source dispatch over one captured version and budget. Pivot-result
 * sources read retained rendered cells at the current report placement; they
 * never recalculate against live source records. Semantic PivotChart tree
 * projection remains a distinct consumer of the retained Pivot result. */
export function readCandidateChartSource(input: Immutable<WorkbookState>, chartSheetId: string,
  source: Immutable<ChartDataSource>, options: Immutable<ChartDataOptions>, limits: CalculationLimits, budget: CalculationBudget) {
  const state = ownData(input);
  switch (source.kind) {
    case "range": return readCandidateRangeChart(state, source, options, limits, budget);
    case "table": return readCandidateTableChart(state, source, options, limits, budget);
    case "namedRange": return readCandidateNamedChart(state, chartSheetId, source, options, limits, budget);
    case "pivotTableResult": {
      budget.charge("maxCellReads", 1);
      const id = source.pivotTableId;
      if (!Object.hasOwn(state.document.pivotTables, id) || !Object.hasOwn(state.calculation.pivots, id)) return null;
      const pivot = state.document.pivotTables[id], {width, height} = state.calculation.pivots[id].layout;
      if (!width || !height) return null;
      return readCandidateRangeChart(state, {kind: "range", orientation: source.orientation, sheetId: pivot.sheetId,
        range: {start: pivot.anchor, end: {row: pivot.anchor.row + height - 1, col: pivot.anchor.col + width - 1}}},
      options, limits, budget);
    }
  }
}
