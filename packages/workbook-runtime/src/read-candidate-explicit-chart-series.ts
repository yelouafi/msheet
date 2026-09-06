import type { ChartDataOptions, ChartType } from "@msheet/core/types";
import type { ChartRangeReference, ChartSeriesSpec } from "./model/chart";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import type { Immutable } from "./internal/owned-data";
import { readCandidateChartVectors } from "./read-candidate-chart-vectors";
import { readCandidateChartSeriesName } from "./read-candidate-chart-series-name";
import { assembleExplicitChartSeries } from "./features/assemble-explicit-chart-series";

export type ExplicitRangeChartSeries = Omit<ChartSeriesSpec, "sourceIndex" | "valuesSource"> & {
  readonly sourceIndex?: never;
  readonly valuesSource: ChartRangeReference;
};

/** Root composition for one explicit series. Source-generated series and chart
 * grouping remain separate owners; no legacy workbook context is used. A source
 * index takes precedence in authored specs, so those specs must be routed to the
 * source-generated reader even when they also retain a valuesSource. */
export function readCandidateExplicitChartSeries(state: Immutable<WorkbookState>,
  spec: Immutable<ExplicitRangeChartSeries>, presentationIndex: number, defaultType: ChartType,
  options: Immutable<ChartDataOptions>, limits: CalculationLimits, budget: CalculationBudget) {
  if (spec.sourceIndex !== undefined) throw new TypeError("Indexed chart series require a source-generated series read.");
  const references = [spec.valuesSource];
  const xIndex = spec.xValuesSource ? references.push(spec.xValuesSource) - 1 : undefined;
  const sizeIndex = spec.bubbleSizeSource ? references.push(spec.bubbleSizeSource) - 1 : undefined;
  const vectors = readCandidateChartVectors(state, references, options, limits, budget);
  const resolvedName = readCandidateChartSeriesName(state, spec, budget);
  return assembleExplicitChartSeries(spec, presentationIndex, defaultType, {values: vectors[0],
    ...(xIndex === undefined ? {} : {xValues: vectors[xIndex]}),
    ...(sizeIndex === undefined ? {} : {bubbleSizes: vectors[sizeIndex]})}, resolvedName, budget);
}
