import {isCoordInBounds, normalizeBounds} from "@msheet/core/bounds";
import {ownData} from "@msheet/core/owned-data";
import type {WorkbookFilterTarget} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";

/** Reapply belongs to the active cell's table before any range filter. */
export function getWorkbookFilterReapplyReadModel(snapshot: WorkbookSessionSnapshot) {
  const sheetId = snapshot.activeSheetId, cell = snapshot.selection.activeCell;
  const table = Object.values(snapshot.workbook.tables).find(table => table.sheetId === sheetId && isCoordInBounds(normalizeBounds(table.range), cell));
  const filters = Object.entries(snapshot.workbook.sheet(sheetId).filters);
  const range = table ? undefined : filters.find(([, filter]) => isCoordInBounds(normalizeBounds(filter.range), cell))
    ?? (filters.length === 1 ? filters[0] : undefined);
  const target: WorkbookFilterTarget | null = table ? {kind: "table", sheetId, tableId: table.id}
    : range ? {kind: "range", sheetId, filterId: range[0]} : null;
  const status = target ? snapshot.workbook.filterReapplyStatus(target) : "noFilter";
  const disabledReason = status === "noFilter" ? "noFilter" as const : snapshot.editing ? "editing" as const
    : status === "worksheetProtected" ? "protected" as const : status === "noCriteria" ? "noCriteria" as const : null;
  const enabled = disabledReason === null;
  return ownData({enabled, command: enabled && target ? {kind: "filter.reapply" as const, target} : null, disabledReason});
}
