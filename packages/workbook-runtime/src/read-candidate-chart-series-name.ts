import { chartLabelText } from "./features/chart-label-text";
import { storeDomainData } from "./model/domain-data";
import type { ChartSeriesSpec } from "./model/chart";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget } from "./model/calculation-limits";
import type { Immutable } from "./internal/owned-data";
import { readCandidateCell } from "./features/candidate-cell";

/** Shared label precedence for series reads over the same captured version. */
export function readCandidateChartSeriesName(state: Immutable<WorkbookState>,
  spec: Immutable<Pick<ChartSeriesSpec, "name" | "nameSource">>, budget: CalculationBudget) {
  let resolvedName: string | undefined;
  if (spec.name === undefined && spec.nameSource) {
    const source = spec.nameSource;
    if (!Object.hasOwn(state.document.sheets, source.sheetId)) throw new RangeError("Chart name worksheet does not exist.");
    const sheet = state.document.sheets[source.sheetId];
    const cell = readCandidateCell({cells: sheet.cells, calculated: state.calculation.cells[source.sheetId] ?? null,
      generated: state.calculation.generated[source.sheetId]}, source.cell.row, source.cell.col, budget);
    resolvedName = chartLabelText(cell ? storeDomainData(cell) : undefined);
  }
  return resolvedName;
}
