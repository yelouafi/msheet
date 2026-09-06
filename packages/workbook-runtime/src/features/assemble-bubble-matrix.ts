import type { ChartSourceOrientation } from "@msheet/core/types";
import type { ChartReferencePoint } from "./chart-reference-vectors";
import { chartPointCell } from "./chart-reference-vectors";
import { chartLabelText } from "./chart-label-text";
import type { ChartMatrixReadModel } from "./assemble-chart-matrix";
import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Classify three numeric role bands, optionally preceded by a label band.
 * Partial invalid first samples are data, not a reason to shift every role. */
export function assembleBubbleMatrix(bands: readonly (readonly Immutable<ChartReferencePoint>[])[],
  orientation: ChartSourceOrientation, budget: CalculationBudget): Immutable<ChartMatrixReadModel> | null {
  if (bands.length !== 3 && bands.length !== 4) return null;
  const labelled = bands.length === 4, roles = bands.slice(labelled ? 1 : 0);
  const count = roles[0].length;
  if (!count || bands.some(band => band.length !== count)) return null;
  budget.charge("maxCellReads", bands.length * count);
  const allInvalid = roles.every(role => role[0].numericValue === null);
  // Conventional labelled headers remain handled by ordinary matrix assembly.
  if (labelled && allInvalid) return null;
  const header = !labelled && allInvalid && roles.every(role => chartLabelText(role[0].cell) !== undefined);
  const start = header ? 1 : 0;
  if (roles.some(role => !role.some((point, index) => index >= start && point.numericValue !== null))) return null;
  budget.charge("maxMaterializedCells", count * (bands.length + 1));
  const categories = Array.from({length: count - start}, (_, index) => {
    const point = labelled ? bands[0][index + start] : undefined;
    const fallback = String(index + 1), text = chartLabelText(point?.cell) ?? fallback;
    budget.charge("maxExpressionSteps", text.length + fallback.length);
    return {index, text, fallback, source: point ? chartPointCell(point) : null};
  });
  return ownData({orientation, hasCategoryLabels: labelled, hasSeriesLabels: header, categories,
    series: roles.map((role, sourceIndex) => {
      const fallback = "Series 1", text = header ? chartLabelText(role[0].cell) ?? fallback : fallback;
      budget.charge("maxExpressionSteps", text.length);
      return {sourceIndex, name: text, label: {text, fallback, source: header ? chartPointCell(role[0]) : null},
        values: role.slice(start).map((point, index) => ({...point, index}))};
    })});
}
