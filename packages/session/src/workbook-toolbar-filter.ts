import { ownData } from "@msheet/core/owned-data";
import { areBoundsEqual, normalizeBounds } from "@msheet/core/bounds";
import { CalculationLimitError } from "@msheet/workbook-runtime";
import type { CellRange } from "@msheet/core/types";
import type { Immutable } from "@msheet/core/owned-data";
import type { WorkbookSessionSnapshot } from "./workbook-session";

export function getWorkbookToolbarFilterReadModel(snapshot: WorkbookSessionSnapshot) {
  const sheetId = snapshot.activeSheetId, sheet = snapshot.workbook.sheet(sheetId);
  const ids = Object.keys(sheet.filters), hasRangeFilters = ids.length > 0;
  let range: Immutable<CellRange> | null = null, limitReached = false;
  if (snapshot.selection.ranges.length === 1) {
    const bounds = normalizeBounds(snapshot.selection.ranges[0]);
    if (bounds.topLeft.row < bounds.bottomRight.row) range = {start: bounds.topLeft, end: bounds.bottomRight};
    else {
      try {range = snapshot.workbook.currentRegion(sheetId, snapshot.selection.activeCell);}
      catch (error) {if (error instanceof CalculationLimitError) limitReached = true; else throw error;}
      if (range && range.start.row === range.end.row) range = null;
    }
  }
  const existing = sheet.filters.default;
  const canCreateFilter = !!range && !sheet.protection && (!existing || !areBoundsEqual(normalizeBounds(existing.range), normalizeBounds(range))
    || Object.keys(existing.criteria).length > 0);
  const canClearFilters = hasRangeFilters && !sheet.protection;
  const command = hasRangeFilters ? {kind: "workbook.batch" as const,
    commands: ids.map(filterId => ({kind: "filter.remove" as const, target: {kind: "range" as const, sheetId, filterId}}))}
    : range ? {kind: "filter.set" as const, target: {kind: "range" as const, sheetId, filterId: "default"}, range, criteria: {}} : null;
  const state = snapshot.editing ? "editingUnavailable" : hasRangeFilters ? canClearFilters ? "clearFilter" : "unavailable"
    : canCreateFilter ? "createFilter" : "unavailable";
  const enabled = !snapshot.editing && (hasRangeFilters ? canClearFilters : canCreateFilter);
  // Why the primary filter command is unavailable, for menus and tooltips.
  const disabledReason = enabled ? null : snapshot.editing ? "editing" as const : sheet.protection ? "protected" as const
    : limitReached ? "calculationLimit" as const : snapshot.selection.ranges.length !== 1 ? "multipleRanges" as const : "noRange" as const;
  return ownData({canCreateFilter, canClearFilters, range, limitReached,
    primary: {active: hasRangeFilters, enabled, disabledReason, state, command}});
}
