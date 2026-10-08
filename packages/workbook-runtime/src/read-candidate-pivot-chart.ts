import type { PivotChartData } from "./model/pivot-chart-read";
import { projectPivotChartVisibility } from "./features/pivot-chart-visibility";
import { createCandidateChartVisibility } from "./create-candidate-chart-visibility";
import { applyPivotChartPresentation } from "./features/pivot-chart-presentation";
import type { ChartSheetObjectSpec } from "./model/chart";
import { formatPivotMemberValue } from "@msheet/pivot";
import { isNumericValue, numberBackend, type NumericBackend } from "@msheet/core/numeric";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget } from "./model/calculation-limits";
import { restoreValue } from "./model/value";
import { ownData, type Immutable } from "./internal/owned-data";
import { projectPivotChart } from "./features/project-pivot-chart";

/** Semantic PivotChart source read. Labels use the retained effective field
 * schema, and values use the retained result. Placement comes from the same
 * version's authored report. Missing intersections have no worksheet coordinate. */
export function readCandidatePivotChart(input: Immutable<WorkbookState>, pivotId: string, budget: CalculationBudget,
  presentation: Immutable<Pick<ChartSheetObjectSpec, "series" | "seriesStyles" | "dataOptions">> = {}, numericBackend: NumericBackend = numberBackend): Immutable<PivotChartData> | null {
  const state = ownData(input);
  budget.charge("maxCellReads", 1);
  if (!Object.hasOwn(state.document.pivotTables, pivotId) || !Object.hasOwn(state.calculation.pivots, pivotId)) return null;
  const pivot = state.document.pivotTables[pivotId], retained = state.calculation.pivots[pivotId];
  budget.charge("maxMaterializedCells", retained.fields.length);
  const fields = new Map(retained.fields.map(field => {budget.charge("maxExpressionSteps", field.id.length); return [field.id, field] as const;}));
  const projection = projectPivotChart(retained.layout, retained.result.measures, member => {
    const field = fields.get(member.fieldId);
    budget.charge("maxExpressionSteps", field?.displayFormat?.length ?? 0);
    budget.charge("maxDependencyEdges", field?.manualGrouping?.groups.length ?? 0);
    return formatPivotMemberValue(restoreValue(member.displayValue), numericBackend, field, state.document.settings);
  }, budget);
  if (!projection) return null;
  budget.charge("maxMaterializedCells", projection.series.length);
  const data = ownData({pivotId, sheetId: pivot.sheetId, sourceRevision: retained.sourceRevision, resultRevision: retained.resultRevision,
    categories: projection.categories, series: applyPivotChartPresentation(projection.series.map(series => {
      budget.charge("maxMaterializedCells", series.points.length);
      return {sourceIndex: series.sourceIndex, semanticKey: series.semanticKey, name: series.name, points: series.points.map(point => {
        budget.charge("maxCellReads", 1);
        const value = restoreValue(point.value);
        return {index: point.index, value: point.value, numericValue: isNumericValue(value) ? numericBackend.toApproxNumber(value) : null,
          cell: point.offset === null ? null : {sheetId: pivot.sheetId, row: pivot.anchor.row + point.offset.row, col: pivot.anchor.col + point.offset.col}};
      })};
    }), presentation, budget)});
  return projectPivotChartVisibility(data, presentation.dataOptions ?? {}, createCandidateChartVisibility(state, budget), budget);
}
export type PivotChartSourceReadModel = NonNullable<ReturnType<typeof readCandidatePivotChart>>;
