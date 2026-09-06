import type { AuthoredPivot } from "../model/workbook";
import { ownData, type Immutable } from "../internal/owned-data";

/** Authored Pivot cleanup reports refresh obligations explicitly. Its caller
 * must derive affected surviving results before publishing a deletion. */
export function preparePivotRemoval(
  pivots: Readonly<Record<string, Immutable<AuthoredPivot>>>,
  removedPivots: readonly string[],
  removedObjects: readonly string[],
) {
  const removed = new Set(removedPivots), objects = new Set(removedObjects);
  const refreshPivotIds: string[] = [];
  const remaining = Object.fromEntries(Object.entries(pivots).flatMap(([id, pivot]) => {
    if (removed.has(id)) return [];
    const filters = pivot.definition.filters.filter(filter => filter.kind !== "slicerItems" || !objects.has(filter.slicerId));
    if (filters.length === pivot.definition.filters.length) return [[id, pivot]];
    refreshPivotIds.push(id);
    return [[id, ownData({...pivot, definition: {...pivot.definition, filters}})]];
  }));
  return ownData({pivots: remaining, refreshPivotIds});
}
