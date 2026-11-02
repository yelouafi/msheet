import {chartRangeSourceBounds, type ChartSourceBounds} from "./chart-series-source";
import {resolveStaticNamedReference} from "./features/static-named-reference";
import type {ChartDataSource} from "./model/chart";
import type {WorkbookState} from "./model/workbook";
import type {CalculationBudget} from "./model/calculation-limits";
import {ownData, type Immutable} from "./internal/owned-data";

/** The cells a chart source covers in this version, as rectangles. Category identity
 * keys only on these cells, so overrides and added vectors never decide it. */
export function readChartSourceBounds(state: Immutable<WorkbookState>, chartSheetId: string, source: Immutable<ChartDataSource> | undefined,
  budget: CalculationBudget): ChartSourceBounds {
  budget.charge("maxCellReads", 1);
  switch (source?.kind) {
    case "range": return chartRangeSourceBounds(source);
    case "table": {
      const table = Object.hasOwn(state.document.tables, source.tableId) ? state.document.tables[source.tableId] : undefined;
      return table ? ownData([{sheetId: table.sheetId, range: table.range}]) : [];
    }
    case "namedRange": {
      const resolved = resolveStaticNamedReference(state.document.namedRanges, state.document.sheets, chartSheetId, source.name, budget, undefined, null, source.scope);
      return resolved.status === "resolved" ? ownData(resolved.areas.map(area => ({sheetId: area.sheetId, range: area.range}))) : [];
    }
    // Sourceless and PivotTable-result charts keep positional styles and read no bounds.
    default: return [];
  }
}
