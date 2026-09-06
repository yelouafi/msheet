import type { ChartSheetObjectSpec, ChartSeriesSpec } from "../model/chart";
import type { CalculationBudget } from "../model/calculation-limits";
import { ownData, type Immutable } from "../internal/owned-data";

/** Semantic keys win over positional legacy overrides. An explicit range/name
 * spec is not a legacy source-index presentation override. First authored match
 * wins deterministically; presentation never replaces source identity or data. */
export function applyPivotChartPresentation<T extends {readonly semanticKey: string; readonly sourceIndex: number; readonly name: string}>(
  series: readonly Immutable<T>[], chart: Immutable<Pick<ChartSheetObjectSpec, "series" | "seriesStyles">>, budget: CalculationBudget) {
  type Entry = {spec: Immutable<ChartSeriesSpec>; index: number};
  const semantic = new Map<string, Entry>(), positional = new Map<number, Entry>();
  budget.charge("maxMaterializedCells", (chart.series?.length ?? 0) + series.length);
  for (let index = 0; index < (chart.series?.length ?? 0); index++) {
    budget.charge("maxCellReads", 1);
    const spec = chart.series![index];
    if (spec.semanticKey !== undefined) {
      budget.charge("maxExpressionSteps", spec.semanticKey.length);
      if (!semantic.has(spec.semanticKey)) semantic.set(spec.semanticKey, {spec, index});
    } else if (spec.sourceIndex !== undefined && !spec.valuesSource && !spec.xValuesSource && !spec.bubbleSizeSource && !spec.nameSource
      && !positional.has(spec.sourceIndex)) positional.set(spec.sourceIndex, {spec, index});
  }
  return ownData(series.map(source => {
    budget.charge("maxCellReads", 1);
    budget.charge("maxExpressionSteps", source.semanticKey.length);
    const entry = semantic.get(source.semanticKey) ?? positional.get(source.sourceIndex), spec = entry?.spec;
    const legacyStyle = chart.seriesStyles?.[entry?.index ?? source.sourceIndex];
    const color = spec?.color ?? spec?.style?.color ?? spec?.style?.fill?.color ?? spec?.style?.line?.color
      ?? legacyStyle?.color ?? legacyStyle?.fill?.color ?? legacyStyle?.line?.color;
    const name = spec?.name ?? source.name;
    budget.charge("maxExpressionSteps", name.length + (color?.length ?? 0));
    return {...source, name, ...(entry ? {presentationIndex: entry.index} : {}),
      ...(spec?.axisGroup ? {axisGroup: spec.axisGroup} : {}), ...(spec?.chartType ? {chartType: spec.chartType} : {}),
      ...(color ? {color} : {})};
  }));
}
