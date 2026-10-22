import {detachChartSource} from "../chart-series-source";
import type { SheetObject } from "../model/chart";

import { ownData, type Immutable } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Retire explicit chart column references with their table columns. Omitted
 * selection still means all columns; losing the last selected column detaches
 * the source instead of retaining a stale table selection. */
export function prepareChartTableColumnRemoval(objects: Readonly<Record<string, Immutable<SheetObject>>>,
  tableId: string, removed: ReadonlySet<string>, budget: CalculationBudget) {
  if (!removed.size) return objects;
  let next: Record<string, Immutable<SheetObject>> | undefined;
  for (const id in objects) {
    if (!Object.hasOwn(objects, id)) continue;
    budget.charge("maxCellReads", 1);
    const object = objects[id], source = object.kind === "chart" ? object.chart?.source : undefined;
    if (object.kind !== "chart" || !object.chart || source?.kind !== "table" || source.tableId !== tableId || source.columnIds === undefined) continue;
    budget.charge("maxCellReads", source.columnIds.length);
    if (!source.columnIds.some(id => removed.has(id))) continue;
    budget.charge("maxMaterializedCells", source.columnIds.length);
    const columnIds = source.columnIds.filter(id => !removed.has(id));
    if (!next) {
      next = Object.create(null) as Record<string, Immutable<SheetObject>>;
      for (const key in objects) {
        if (!Object.hasOwn(objects, key)) continue;
        budget.charge("maxMaterializedCells", 1);
        next[key] = objects[key];
      }
    }
    next[id] = ownData({...object, chart: columnIds.length
      ? {...object.chart, source: {...source, columnIds}} : detachChartSource(object.chart)});
  }
  return next ? ownData(next) : objects;
}
