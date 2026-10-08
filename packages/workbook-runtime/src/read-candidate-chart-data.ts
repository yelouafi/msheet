import {chartVectorFixedAxesIncluded} from "./features/chart-vector-fixed-axes";
import {readChartSourceMatrix} from "./read-chart-source-matrix";
import { inferBubbleSourceRoles } from "./features/infer-bubble-source-roles";
import { chartPointCell } from "./features/chart-reference-vectors";
import type { ChartType } from "@msheet/core/types";
import type { ChartSheetObjectSpec, ChartSeriesSpec, ChartRangeReference } from "./model/chart";
import type { WorkbookState } from "./model/workbook";
import type { CalculationBudget, CalculationLimits } from "./model/calculation-limits";
import { ownData, type Immutable } from "./internal/owned-data";
import { createCandidateChartReader } from "./create-candidate-chart-reader";
import { readCandidateChartSeriesName } from "./read-candidate-chart-series-name";
import { readChartReferenceVectors, type ChartReferencePoint } from "./features/chart-reference-vectors";
import { projectChartVectorVisibility } from "./features/chart-vector-visibility";
import { projectChartMatrixVisibility } from "./features/chart-matrix-visibility";
import { assembleExplicitChartSeries, type ExplicitChartSeriesReadModel } from "./features/assemble-explicit-chart-series";
import { chartLabelText } from "./features/chart-label-text";
import type { ChartMatrixCategory } from "./features/assemble-chart-matrix";

export interface ChartDataReadModel {
  readonly chartType: ChartType;
  readonly categories: readonly Immutable<ChartMatrixCategory>[];
  readonly series: readonly Immutable<ExplicitChartSeriesReadModel & {sourceIndex?: number}>[];
}

/** Ordinary chart composition. Classify sources and establish raw alignment groups,
 * then project visibility before pairing points and category identities. This
 * root has no publication authority. Semantic PivotCharts require their own
 * retained-tree projection and cannot silently use this ordinary-chart path. */
export function readCandidateChartData(input: Immutable<WorkbookState>, chartSheetId: string, chart: Immutable<ChartSheetObjectSpec>,
  limits: CalculationLimits, budget: CalculationBudget): Immutable<ChartDataReadModel> | null {
  if (chart.pivotChart) throw new TypeError("Semantic PivotChart projection is required.");
  const state = ownData(input), options = chart.dataOptions ?? {}, chartType = chart.type ?? "column";
  const reader = createCandidateChartReader(state, limits, budget);
  const original = readChartSourceMatrix(state, chartSheetId, chart, limits, budget, reader);
  const visible = projectChartMatrixVisibility(original, options, reader.visibility, budget);
  const indexed = new Map((original?.series ?? []).map(series => {budget.charge("maxMaterializedCells", 1); return [series.sourceIndex, series] as const;}));
  const included = new Map((visible?.series ?? []).map(series => {budget.charge("maxMaterializedCells", 1); return [series.sourceIndex, series] as const;}));
  const inferred = inferBubbleSourceRoles(chart, original, budget);
  const specs: readonly Immutable<ChartSeriesSpec>[] = inferred ? [inferred.spec] : chart.series ?? (original?.series ?? []).map(series => {
    budget.charge("maxMaterializedCells", 1);
    return {sourceIndex: series.sourceIndex, style: chart.seriesStyles?.[series.sourceIndex]};
  });
  const vectors: (readonly Immutable<ChartReferencePoint>[])[] = [];
  const add = (vector: readonly Immutable<ChartReferencePoint>[]) => {budget.charge("maxMaterializedCells", 1); return vectors.push(vector) - 1;};
  const read = (reference: Immutable<ChartRangeReference>) => add(readChartReferenceVectors([reference], limits, budget, reader.readAreas)[0]);
  const categoryIndex = chart.categorySource ? read(chart.categorySource) : undefined;
  const entries = [];
  // Pie represents the first authored series. Unsupported later series must
  // neither contribute visibility nor become a fallback if the first is absent.
  const representedCount = chartType === "pie" ? Math.min(1, specs.length) : specs.length;
  for (let specIndex = 0; specIndex < representedCount; specIndex++) {
    const presentationIndex = inferred?.presentationIndex ?? specIndex;
    budget.charge("maxCellReads", 1);
    const spec = specs[specIndex], source = spec.sourceIndex === undefined ? undefined : indexed.get(spec.sourceIndex);
    const retained = spec.sourceIndex === undefined ? undefined : included.get(spec.sourceIndex);
    if (spec.sourceIndex !== undefined && (!source || !retained)) continue;
    if (!source && !spec.valuesSource) continue;
    // Bubble allows an explicit Y role alongside an indexed source label.
    const y = source && !(chartType === "bubble" && spec.valuesSource) ? add(source.values) : read(spec.valuesSource!);
    const x = inferred ? add(inferred.x.values) : spec.xValuesSource ? read(spec.xValuesSource) : undefined;
    const size = inferred ? add(inferred.size.values) : spec.bubbleSizeSource ? read(spec.bubbleSizeSource) : undefined;
    const type = spec.chartType ?? chartType;
    if (type !== "scatter" && type !== "bubble"
      && [y, x, size].some(index => index !== undefined && !chartVectorFixedAxesIncluded(vectors[index], options, reader.visibility, budget))) continue;
    entries.push({spec, presentationIndex, y, x, size, source, retained, paired: type === "scatter" || type === "bubble"});
  }
  const projected = new Map<number, readonly Immutable<ChartReferencePoint>[]>();
  const group = (indices: number[]) => {
    budget.charge("maxMaterializedCells", indices.length);
    const result = projectChartVectorVisibility(indices.map(index => vectors[index]), options, reader.visibility, budget);
    indices.forEach((index, offset) => projected.set(index, result[offset]));
  };
  const categorical: number[] = categoryIndex === undefined ? [] : [categoryIndex];
  for (const entry of entries) {
    const indices = [entry.y, ...(entry.x === undefined ? [] : [entry.x]), ...(entry.size === undefined ? [] : [entry.size])];
    if (entry.paired) {
      // Without an explicit X vector, categories supply scatter X positions.
      // Their visibility therefore belongs to this series' alignment group.
      if (entry.x === undefined && categoryIndex !== undefined) indices.push(categoryIndex);
      group(indices);
    } else categorical.push(...indices);
  }
  if (categorical.length) group(categorical);
  const series = [];
  for (const entry of entries) {
    let values = projected.get(entry.y)!;
    // An indexed label does not bound an explicit Bubble Y role's points.
    if (entry.retained && !(chartType === "bubble" && entry.spec.valuesSource)) {
      budget.charge("maxMaterializedCells", entry.retained.values.length + values.length);
      const allowed = new Set(entry.retained.values.map(point => {budget.charge("maxCellReads", 1); return point.index;}));
      values = values.filter(point => {budget.charge("maxCellReads", 1); return allowed.has(point.index);});
    }
    const item = assembleExplicitChartSeries(entry.spec, entry.presentationIndex, chartType,
      {values, ...(entry.x === undefined ? {} : {xValues: projected.get(entry.x)!}), ...(entry.size === undefined ? {} : {bubbleSizes: projected.get(entry.size)!})},
      readCandidateChartSeriesName(state, entry.spec, budget) ?? entry.source?.name, budget);
    if (chartType === "bubble" && !item.points.length) continue;
    series.push({...item, ...(entry.spec.sourceIndex === undefined ? {} : {sourceIndex: entry.spec.sourceIndex})});
    if (chartType === "pie") break;
  }
  // A valid inferred Bubble definition survives an entirely hidden source.
  // Its visible projection is empty, while its durable role ranges still exist.
  if (!series.length && (chartType !== "bubble" || !entries.length && !inferred)) return null;
  const labels = new Map<number, Immutable<ChartMatrixCategory>>();
  if (categoryIndex === undefined) {
    for (const category of original?.categories ?? []) {budget.charge("maxMaterializedCells", 1); labels.set(category.index, category);}
  } else for (const point of projected.get(categoryIndex) ?? []) {
    budget.charge("maxMaterializedCells", 1);
    const fallback = String(point.index + 1), text = chartLabelText(point.cell) ?? fallback;
    budget.charge("maxExpressionSteps", text.length + fallback.length);
    labels.set(point.index, {index: point.index, fallback, text, source: chartPointCell(point)});
  }
  const positions = new Set<number>();
  // Explicit Scatter roles have independent cardinality and visibility. Their
  // missing points must not erase source category labels or trailing gaps.
  if (chartType === "scatter" && entries.some(entry => entry.source === undefined)) {
    for (const index of labels.keys()) {
      budget.charge("maxMaterializedCells", 1);
      positions.add(index);
    }
  }
  // Fully explicit vectors own their cardinality. Mixed indexed/explicit
  // series still share the source category count and its padding rules.
  const categoryLimit = (categoryIndex === undefined || entries.some(entry => entry.source !== undefined)) && original && chartType !== "scatter" && chartType !== "bubble" ? original.categories.length : Infinity;
  for (const item of series) for (const point of item.points) {
    budget.charge("maxMaterializedCells", 1);
    if (point.index < categoryLimit) positions.add(point.index);
  }
  const categories = [...positions].sort((a, b) => {budget.charge("maxExpressionSteps", 1); return a - b;}).map(index => {
    budget.charge("maxMaterializedCells", 1);
    const text = String(index + 1);
    return labels.get(index) ?? {index, text, fallback: text, source: null};
  });
  return ownData({chartType, categories, series});
}
