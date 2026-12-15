import {doBoundsIntersect, isBoundsContained, normalizeBounds} from "@msheet/core/bounds";
import {chartSourceLineIdentity, chartSeriesRangeReferenceKeys, chartCategoryLineOrientation, dedupeChartCategoryLines} from "../chart-series-source";
import {RangeMoveReferenceError} from "./move-reference-error";
import type {RangeMoveReferenceOwner} from "../command-rejection";
import type {ChartCellReference} from "@msheet/core/types";
import type {ChartRangeReference, SheetObject} from "../model/chart";
import type {CalculationBudget} from "../model/calculation-limits";
import {ownData, type Immutable} from "../internal/owned-data";
import {equalData} from "../internal/equal-data";
import {moveDirectRangeReference, type DirectRangeMove} from "./move-direct-reference";

/** Project explicit chart data/text references from one captured workbook.
 * Chart anchors, cached data and table/name/Pivot identities have other owners.
 * Area order is data order and must not be replaced by a bounding rectangle. */
export function moveChartReferences(current: Readonly<Record<string, Immutable<SheetObject>>>, move: DirectRangeMove,
  budget: CalculationBudget) {
  const projectRange = <T extends Immutable<ChartRangeReference>>(reference: T): T => {
    if (reference.range !== undefined) {
      const next = moveDirectRangeReference(reference, move, budget);
      return next === reference ? reference : ownData({...reference, ...next}) as T;
    }
    budget.charge("maxMaterializedCells", reference.areas.length);
    const areas = reference.areas.map(area => moveDirectRangeReference({sheetId: reference.sheetId, range: area}, move, budget));
    if (areas.some(area => area.sheetId !== areas[0].sheetId))
      throw new TypeError("Moved chart areas cannot reference different worksheets.");
    const next = {...reference, sheetId: areas[0]?.sheetId ?? reference.sheetId, areas: areas.map(area => area.range)};
    return equalData(next, reference) ? reference : ownData(next) as T;
  };
  const range = <T extends Immutable<ChartRangeReference>>(reference: T, owner: RangeMoveReferenceOwner): T => {
    try {return projectRange(reference);}
    catch (error) {
      if (error instanceof TypeError) throw new RangeMoveReferenceError(error.message, owner);
      throw error;
    }
  };
  const cell = (reference: Immutable<ChartCellReference>) => {
    const next = moveDirectRangeReference({sheetId: reference.sheetId, range: {start: reference.cell, end: reference.cell}}, move, budget);
    return next.sheetId === reference.sheetId && equalData(next.range.start, reference.cell) ? reference
      : {...reference, sheetId: next.sheetId, cell: next.range.start};
  };
  const text = <T extends {readonly source?: Immutable<ChartCellReference>}>(value: T): T =>
    value.source ? {...value, source: cell(value.source)} : value;
  const result: Record<string, Immutable<SheetObject>> = Object.create(null);
  let changed = false;
  for (const id in current) {
    if (!Object.hasOwn(current, id)) continue;
    budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1);
    const object = current[id]; result[id] = object;
    switch (object.kind) {
      case "image": case "slicer": continue;
      case "chart": break;
      default: {const unexpected: never = object; throw new TypeError(`Unknown moved sheet object: ${String(unexpected)}`);}
    }
    if (!object.chart) continue;
    const owner = (path: string): RangeMoveReferenceOwner => ({kind: "partialReference", sheetId: object.sheetId, id: `${object.id}:${path}`});
    const chart = {...object.chart};
    if (chart.source?.kind === "range") chart.source = range(chart.source, owner("source"));
    if (chart.categorySource) chart.categorySource = range(chart.categorySource, owner("categorySource"));
    if (chart.series) {
      budget.charge("maxMaterializedCells", chart.series.length);
      chart.series = chart.series.flatMap((original, index) => {
        const series = {...original};
        for (const key of chartSeriesRangeReferenceKeys) {
          if (!series[key]) continue;
          // A partial move cannot transport this identity as one direct range.
          if (key === "sourceLine" && series[key].range && series[key].sheetId === move.sourceSheetId) {
            const bounds = normalizeBounds(series[key].range);
            if (doBoundsIntersect(move.bounds, bounds) && !isBoundsContained(move.bounds, bounds)) return [];
          }
          const projected = range(series[key], owner(`series[${index}].${key}`));
          if (key === "sourceLine" && (!chart.source || !chartSourceLineIdentity(projected, chart.source.orientation))) return [];
          series[key] = projected;
        }
        if (series.nameSource) series.nameSource = cell(series.nameSource);
        return [series];
      });
    }
    const categoryOrientation = chartCategoryLineOrientation(chart);
    if (chart.categoryStyles && categoryOrientation) {
      budget.charge("maxMaterializedCells", chart.categoryStyles.length);
      const target = {topLeft: move.start, bottomRight: {row: move.start.row + move.bounds.bottomRight.row - move.bounds.topLeft.row,
        col: move.start.col + move.bounds.bottomRight.col - move.bounds.topLeft.col}};
      const styles = dedupeChartCategoryLines(chart.categoryStyles.flatMap((style, index) => {
        if (!style.sourceLine) return [style];
        // A line split by the move, or one whose cells the move overwrites, is no longer one category.
        if (style.sourceLine.range) {
          const bounds = normalizeBounds(style.sourceLine.range);
          const moved = style.sourceLine.sheetId === move.sourceSheetId && doBoundsIntersect(move.bounds, bounds);
          if (moved ? !isBoundsContained(move.bounds, bounds) : style.sourceLine.sheetId === move.targetSheetId && doBoundsIntersect(target, bounds)) return [];
        }
        const line = range(style.sourceLine, owner(`categoryStyles[${index}].sourceLine`));
        if (!chartSourceLineIdentity(line, categoryOrientation)) return [];
        return [line === style.sourceLine ? style : {...style, sourceLine: line}];
      }), categoryOrientation);
      if (styles.length) chart.categoryStyles = styles; else delete chart.categoryStyles;
    }
    if (chart.titleOptions) chart.titleOptions = text(chart.titleOptions);
    if (chart.axes) {
      const axes = {...chart.axes};
      for (const key of ["primaryCategory", "primaryValue", "secondaryCategory", "secondaryValue"] as const) {
        const axis = axes[key];
        if (axis?.title) axes[key] = {...axis, title: text(axis.title)};
      }
      chart.axes = axes;
    }
    if (!equalData(chart, object.chart)) {result[id] = ownData({...object, chart}); changed = true;}
  }
  return changed ? ownData(result) : current;
}
