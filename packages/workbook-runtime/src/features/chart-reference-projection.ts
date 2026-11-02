import {chartSourceLineIdentity, chartSeriesRangeReferenceKeys, detachChartSource, chartCategoryLineOrientation, dedupeChartCategoryLines} from "../chart-series-source";
import type { ChartRangeReference, SheetObject } from "../model/chart";
import type { ChartCellReference } from "@msheet/core/types";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Shared chart-field lifecycle: removal and presentation are independent of
 * the coordinate transform used for its explicit references. */
export function prepareChartReferenceProjection(current: Readonly<Record<string, Immutable<SheetObject>>>, projection: {
  readonly range: <T extends Immutable<ChartRangeReference>>(source: T | undefined) => (Omit<T, "range" | "areas"> & Immutable<ChartRangeReference>) | undefined;
  readonly reanchorLine?: (source: Immutable<ChartRangeReference>, orientation: "rows" | "columns" | undefined) => Immutable<ChartRangeReference> | undefined;
  readonly cell: (source: Immutable<ChartCellReference> | undefined) => Immutable<ChartCellReference> | undefined;
}, budget: CalculationBudget) {
  const {range, cell} = projection;
  const text = <T extends {readonly source?: Immutable<ChartCellReference>}>(input: T) => {
    const source = cell(input.source);
    if (source === input.source) return input;
    const {source: _source, ...rest} = input;
    return source ? {...rest, source} : rest;
  };
  const objects: Record<string, Immutable<SheetObject>> = Object.create(null);
  let changed = false;
  for (const id in current) {
    if (!Object.hasOwn(current, id)) continue;
    budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1);
    const object = current[id]; objects[id] = object;
    if (object.kind !== "chart" || !object.chart) continue;
    let chart = {...object.chart};
    if (chart.source?.kind === "range") {
      const source = range(chart.source);
      if (source) chart.source = source; else chart = detachChartSource(chart);
    }
    if (chart.categorySource) {
      const source = range(chart.categorySource);
      if (source) chart.categorySource = source; else delete chart.categorySource;
    }
    if (chart.series) {
      budget.charge("maxMaterializedCells", chart.series.length);
      chart.series = chart.series.flatMap(original => {
        const item = {...original};
        for (const key of chartSeriesRangeReferenceKeys) {
          let source = range(item[key]);
          if (key === "sourceLine" && item[key] && !source) source = projection.reanchorLine?.(item[key], object.chart?.source?.orientation);
          if (key === "sourceLine" && source && (!object.chart?.source || !chartSourceLineIdentity(source, object.chart.source.orientation))) return [];
          if (item[key] && !source && (key === "sourceLine" || key === "valuesSource")) return [];
          if (source) item[key] = source; else delete item[key];
        }
        const source = cell(item.nameSource);
        if (source) item.nameSource = source; else delete item.nameSource;
        return [item];
      });
    }
    const categoryOrientation = chartCategoryLineOrientation(chart);
    if (chart.categoryStyles && categoryOrientation) {
      budget.charge("maxMaterializedCells", chart.categoryStyles.length);
      const styles = dedupeChartCategoryLines(chart.categoryStyles.flatMap(style => {
        if (!style.sourceLine) return [style];
        const line = range(style.sourceLine) ?? projection.reanchorLine?.(style.sourceLine, categoryOrientation);
        if (!line || !chartSourceLineIdentity(line, categoryOrientation)) return [];
        return [line === style.sourceLine ? style : {...style, sourceLine: line}];
      }), categoryOrientation);
      if (styles.length) chart.categoryStyles = styles; else delete chart.categoryStyles;
    }
    if (chart.titleOptions) chart.titleOptions = text(chart.titleOptions);
    if (chart.axes) {
      const axes = {...chart.axes};
      for (const key of ["primaryCategory", "primaryValue", "secondaryCategory", "secondaryValue"] as const) {
        const item = axes[key];
        if (item?.title) axes[key] = {...item, title: text(item.title)};
      }
      chart.axes = axes;
    }
    if (!equalData(chart, object.chart)) {objects[id] = ownData({...object, chart}); changed = true;}
  }
  return changed ? ownData(objects) : current;
}
