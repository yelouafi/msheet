import {chartSeriesRangeReferenceKeys, detachChartSource} from "../chart-series-source";
import type { SheetObject } from "../model/chart";

import { detachData } from "../internal/detach-data";
import { equalData } from "../internal/equal-data";
import { ownData, type Immutable } from "../internal/owned-data";

/** Remove object owners and sever explicit references to removed sources.
 * Literal titles, series labels and retained object identities remain intact. */
export function prepareSheetObjectRemoval(input: {
  readonly sheetId?: string;
  readonly objects: Readonly<Record<string, Immutable<SheetObject>>>;
  readonly removedTables: readonly string[];
  readonly removedPivots: readonly string[];
}) {
  const tables = new Set(input.removedTables), pivots = new Set(input.removedPivots);
  const objects: Record<string, Immutable<SheetObject>> = Object.create(null);
  const removedObjectIds: string[] = [];
  for (const [id, object] of Object.entries(input.objects)) {
    if (input.sheetId !== undefined && object.sheetId === input.sheetId) { removedObjectIds.push(id); continue; }
    switch (object.kind) {
      case "image": objects[id] = object; break;
      case "slicer": {
        const pivotTableIds = object.slicer.pivotTableIds.filter(pivotId => !pivots.has(pivotId));
        if (!pivotTableIds.length) { removedObjectIds.push(id); break; }
        objects[id] = pivotTableIds.length === object.slicer.pivotTableIds.length ? object
          : ownData({...object, slicer: {...object.slicer, pivotTableIds}});
        break;
      }
      case "chart": {
        if (!object.chart) { objects[id] = object; break; }
        const source = object.chart.source;
        if (object.chart.pivotChart && source?.kind === "pivotTableResult" && pivots.has(source.pivotTableId)) {
          removedObjectIds.push(id); break;
        }
        const chart = detachData<NonNullable<Extract<SheetObject, {kind: "chart"}>["chart"]>>(object.chart);
        if (input.sheetId !== undefined) {
          if (chart.categorySource?.sheetId === input.sheetId) delete chart.categorySource;
          if (chart.categoryStyles?.some(style => style.sourceLine?.sheetId === input.sheetId)) {
            chart.categoryStyles = chart.categoryStyles.filter(style => style.sourceLine?.sheetId !== input.sheetId);
            if (!chart.categoryStyles.length) delete chart.categoryStyles;
          }
          if (chart.titleOptions?.source?.sheetId === input.sheetId) delete chart.titleOptions.source;
          for (const axis of Object.values(chart.axes ?? {})) if (axis?.title?.source?.sheetId === input.sheetId) delete axis.title.source;
          if (chart.series) chart.series = chart.series.filter(series => series.valuesSource?.sheetId !== input.sheetId && series.sourceLine?.sheetId !== input.sheetId).map(series => {
            for (const key of chartSeriesRangeReferenceKeys) if (series[key]?.sheetId === input.sheetId) delete series[key];
            if (series.nameSource?.sheetId === input.sheetId) delete series.nameSource;
            return series;
          });
        }
        if (source) {
          let removed: boolean;
          switch (source.kind) {
            case "range": removed = source.sheetId === input.sheetId; break;
            case "table": removed = tables.has(source.tableId); break;
            // Ordinary charts retain their Pivot reference; resolution yields no data
            // until the source exists again. Semantic PivotCharts were removed above.
            case "pivotTableResult": removed = false; break;
            // Names resolve against final batch state in chart-name-sources.
            case "namedRange": removed = false; break;
            default: { const exhaustive: never = source; throw new Error(`Unknown chart source: ${String(exhaustive)}`); }
          }
          if (removed) {
            objects[id] = ownData({...object, chart: detachChartSource(chart)});
            break;
          }
        }
        objects[id] = equalData(chart, object.chart) ? object : ownData({...object, chart});
        break;
      }
      default: { const exhaustive: never = object; throw new Error(`Unknown sheet object: ${String(exhaustive)}`); }
    }
  }
  return ownData({objects, removedObjectIds});
}
