import {filterBody, prepareFilterSnapshotRows} from "./filter-snapshot-rows";
import type { AuthoredRangeFilter } from "../model/workbook";
import type { WorksheetFilterCriterion } from "@msheet/core/types";
import type { AxisProjection } from "../internal/axis-splice";
import { projectStructuralRange } from "../internal/structural-range";
import { ownData, type Immutable } from "../internal/owned-data";
import { equalData } from "../internal/equal-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Project authored geometry and its visibility snapshot; inserted rows start visible. */
export function prepareStructuralFilters(current: Readonly<Record<string, Immutable<AuthoredRangeFilter>>> | undefined,
  axis: "row" | "col", splice: AxisProjection, budget: CalculationBudget, droppedBodies?: {top: number; bottom: number}[], preserveEmptySnapshot = false) {
  if (current === undefined) return current;
  const result: Record<string, Immutable<AuthoredRangeFilter>> = Object.create(null);
  let changed = false;
  for (const id in current) {
    if (!Object.hasOwn(current, id)) continue;
    budget.charge("maxCellReads", 1);
    const filter = current[id], range = projectStructuralRange(filter.range, axis, splice);
    if (!range) {droppedBodies?.push(filterBody(filter)); changed = true; continue;}
    budget.charge("maxMaterializedCells", 1);
    let criteria = filter.criteria, sort = filter.sort, removedCriterion = false;
    if (axis === "col") {
      const next: Record<number, Immutable<WorksheetFilterCriterion>> = Object.create(null);
      for (const key in criteria) {
        if (!Object.hasOwn(criteria, key)) continue;
        budget.charge("maxCellReads", 1);
        const col = Number(key);
        if (String(col) !== key) throw new TypeError("Invalid structural filter column.");
        const destination = splice.mapIndex(col);
        if (destination === null) {removedCriterion = true; continue;}
        budget.charge("maxMaterializedCells", 1);
        next[destination] = criteria[col];
      }
      criteria = equalData(next, criteria) ? criteria : ownData(next);
      if (sort) {
        const col = splice.mapIndex(sort.col);
        sort = col === null ? undefined : col === sort.col ? sort : ownData({...sort, col});
      }
    }
    // Removed header/total rows must not silently promote body rows into roles
    // that exclude those rows from filtering.
    const hasHeaders = filter.hasHeaders && (axis !== "row" || splice.mapIndex(filter.range.start.row) !== null);
    const hasTotals = filter.hasTotals && (axis !== "row" || splice.mapIndex(filter.range.end.row) !== null);
    if (removedCriterion) droppedBodies?.push(filterBody(filter));
    const hiddenRows = removedCriterion || !preserveEmptySnapshot && Object.keys(criteria).length === 0 ? {}
      : prepareFilterSnapshotRows(filter.hiddenRows, {top: range.start.row + Number(hasHeaders), bottom: range.end.row - Number(hasTotals)}, budget, axis === "row" ? row => splice.mapIndex(row) : undefined);
    const next = {...filter, range, criteria, hasHeaders, hasTotals, hiddenRows};
    if (sort) next.sort = sort; else delete next.sort;
    result[id] = equalData(next, filter) ? filter : ownData(next);
    changed ||= result[id] !== filter;
  }
  return changed ? ownData(result) : current;
}
