import type { ChartRangeReference, SheetObject } from "../model/chart";
import type { GeneratedReferenceRegion } from "../model/generated-reference-region";
import { projectStructuralAreaReference } from "./structural-area-reference";
import type { ChartCellReference } from "@msheet/core/types";
import type { AxisSplice } from "../internal/axis-splice";
import { projectStructuralRange } from "../internal/structural-range";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Explicit chart references only; table/name/Pivot identities have separate
 * lifecycle owners. This does not move chart anchors or recapture chart data. */
export function prepareStructuralChartReferences(current: Readonly<Record<string, Immutable<SheetObject>>>,
  sheetId: string, axis: "row" | "col", splice: AxisSplice, budget: CalculationBudget, generatedRegions?: readonly GeneratedReferenceRegion[]) {
  const range = <T extends Immutable<ChartRangeReference>>(source: T | undefined): (Omit<T, "range" | "areas"> & Immutable<ChartRangeReference>) | undefined => {
    if (!source || source.sheetId !== sheetId) return source;
    budget.charge("maxCellReads", 1);
    if (source.areas !== undefined || generatedRegions?.length) {
      const projected = projectStructuralAreaReference({sheetId: source.sheetId, areas: source.areas ?? [source.range!]},
        sheetId, axis, splice, generatedRegions ?? [], budget);
      if (!projected) return undefined;
      const {range: _range, areas: _areas, ...rest} = source;
      const next = projected.areas.length === 1 ? {...rest, range: projected.areas[0]} : {...rest, areas: projected.areas};
      return equalData(next, source) ? source : next;
    }
    const projected = projectStructuralRange(source.range!, axis, splice, "reference");
    return projected === null ? undefined : projected === source.range ? source : {...source, range: projected};
  };
  const cell = (source: Immutable<ChartCellReference> | undefined) => {
    if (!source || source.sheetId !== sheetId) return source;
    budget.charge("maxCellReads", 1);
    if (generatedRegions?.length) {
      const reference = projectStructuralAreaReference({sheetId: source.sheetId, areas: [{start: source.cell, end: source.cell}]},
        sheetId, axis, splice, generatedRegions, budget);
      if (!reference) return undefined;
      const areas = reference.areas;
      if (areas.length !== 1 || !equalData(areas[0].start, areas[0].end))
        throw new TypeError("A chart cell reference must resolve to one cell.");
      return equalData(areas[0].start, source.cell) ? source : {...source, cell: areas[0].start};
    }
    const value = source.cell[axis], projected = splice.mapReferenceInterval(value, value);
    return projected === null ? undefined : projected[0] === value ? source : {...source, cell: {...source.cell, [axis]: projected[0]}};
  };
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
    const chart = {...object.chart};
    if (chart.source?.kind === "range") {
      const source = range(chart.source);
      if (source) chart.source = source; else delete chart.source;
    }
    if (chart.categorySource) {
      const source = range(chart.categorySource);
      if (source) chart.categorySource = source; else delete chart.categorySource;
    }
    if (chart.series) {
      budget.charge("maxMaterializedCells", chart.series.length);
      chart.series = chart.series.flatMap(original => {
        const item = {...original}, values = range(item.valuesSource);
        if (item.valuesSource && !values) return [];
        if (values) item.valuesSource = values;
        for (const key of ["xValuesSource", "bubbleSizeSource"] as const) {
          const source = range(item[key]);
          if (source) item[key] = source; else delete item[key];
        }
        const source = cell(item.nameSource);
        if (source) item.nameSource = source; else delete item.nameSource;
        return [item];
      });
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
