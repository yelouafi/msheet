import type {ChartSheetObjectSpec} from "../model/chart";
import type {Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";

/** PivotChart edits may change presentation, while their categories and series
 * membership continue to come from the retained Pivot result. */
export function validatePivotChartEdit(chart: Immutable<ChartSheetObjectSpec> | undefined, budget: CalculationBudget) {
  if (!chart?.pivotChart) return;
  if (chart.categorySource !== undefined) throw new TypeError("Convert the PivotChart before overriding its category source.");
  for (const [index, series] of (chart.series ?? []).entries()) {
    budget.charge("maxCellReads", 1);
    if (series.valuesSource !== undefined || series.xValuesSource !== undefined || series.bubbleSizeSource !== undefined || series.nameSource !== undefined)
      throw new TypeError("Convert the PivotChart before overriding its series sources.");
    if (!series.semanticKey && series.sourceIndex !== undefined && series.sourceIndex !== index)
      throw new TypeError("Convert the PivotChart before reordering its source series.");
  }
}
