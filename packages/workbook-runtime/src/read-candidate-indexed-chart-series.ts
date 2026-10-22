import {resolveChartMatrixSeries} from "./features/resolve-chart-matrix-series";
import type { ChartDataOptions, ChartType } from "@msheet/core/types";
import type { ChartDataSource, ChartSeriesSpec, ChartRangeReference } from "./model/chart";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import { ownData, type Immutable } from "./internal/owned-data";
import { readCandidateChartSource } from "./read-candidate-chart-source";
import { readCandidateChartSeriesName } from "./read-candidate-chart-series-name";
import { createCandidateChartReader } from "./create-candidate-chart-reader";
import { readChartReferenceVectors } from "./features/chart-reference-vectors";
import { projectChartMatrixVisibility } from "./features/chart-matrix-visibility";
import { projectChartVectorVisibility } from "./features/chart-vector-visibility";
import { assembleIndexedChartSeries } from "./features/assemble-indexed-chart-series";

/** Resolve and align one indexed series on one captured version. Keep original
 * vectors until source visibility and auxiliary visibility have been composed;
 * shortening Y first would make equal-length X/size masks align incorrectly. */
export function readCandidateIndexedChartSeries(input: Immutable<WorkbookState>, chartSheetId: string, source: Immutable<ChartDataSource>,
  spec: Immutable<ChartSeriesSpec>, presentationIndex: number, defaultType: ChartType,
  options: Immutable<ChartDataOptions>, limits: CalculationLimits, budget: CalculationBudget) {
  if (!spec.sourceLine && (!Number.isSafeInteger(spec.sourceIndex) || spec.sourceIndex! < 0)) throw new TypeError("Invalid chart source index.");
  const state = ownData(input), reader = createCandidateChartReader(state, limits, budget);
  const original = readCandidateChartSource(state, chartSheetId, source, {}, limits, budget);
  const visible = projectChartMatrixVisibility(original, options, reader.visibility, budget);
  const selected = resolveChartMatrixSeries(spec, original, budget);
  const included = visible?.series.find(series => series.sourceIndex === selected?.sourceIndex);
  if (!selected || !included) return null;
  const references: Immutable<ChartRangeReference>[] = [];
  const xIndex = spec.xValuesSource ? references.push(spec.xValuesSource) : undefined;
  const sizeIndex = spec.bubbleSizeSource ? references.push(spec.bubbleSizeSource) : undefined;
  const auxiliary = readChartReferenceVectors(references, limits, budget, reader.readAreas);
  const vectors = projectChartVectorVisibility([selected.values, ...auxiliary], options, reader.visibility, budget);
  budget.charge("maxMaterializedCells", included.values.length + vectors[0].length);
  const positions = new Set(included.values.map(point => {budget.charge("maxCellReads", 1); return point.index;}));
  const values = vectors[0].filter(point => {budget.charge("maxCellReads", 1); return positions.has(point.index);});
  const aligned = {...visible!, series: [{...included, values}]};
  return assembleIndexedChartSeries(aligned, {...spec, sourceIndex: selected.sourceIndex}, presentationIndex, defaultType,
    {...(xIndex === undefined ? {} : {xValues: vectors[xIndex]}), ...(sizeIndex === undefined ? {} : {bubbleSizes: vectors[sizeIndex]})},
    readCandidateChartSeriesName(state, spec, budget), budget);
}
