import { ownData } from "@msheet/core/owned-data";

import { normalizeWorksheetColor } from "@msheet/core/worksheet-filters";
import { concreteEffectiveFormat, CalculationLimitError } from "@msheet/workbook-runtime";
import {
  getWorkbookFilterSource,
  type WorkbookFilterTarget,
  type WorkbookFilterCommand,
} from "./workbook-filter-source";
import type { WorkbookSessionSnapshot } from "./workbook-session";

/** Enumerate effective colors, including formatted blanks and table/conditional styles.
 * This bounded dense query runs separately from sparse value enumeration. */
export function getWorkbookTableFilterColorsReadModel(snapshot: WorkbookSessionSnapshot, tableId: string, columnId: string) {
  return getWorkbookFilterColorsReadModel(snapshot, {kind: "table", tableId, columnId});
}

export function getWorkbookFilterColorsReadModel(snapshot: WorkbookSessionSnapshot, target: WorkbookFilterTarget) {
  const source = getWorkbookFilterSource(snapshot, target);
  if (!source) return Object.freeze({status: "unavailable" as const});
  const {header, body, sheetId} = source;
  try {
    const colors = new Map<string, {key: string; target: "bgColor" | "textColor"; color: string | null; count: number}>();
    const add = (target: "bgColor" | "textColor", color: string | null, count: number) => {
      const key = JSON.stringify([target, color]), existing = colors.get(key);
      if (existing) existing.count += count; else colors.set(key, {key, target, color, count});
    };
    if (body) for (const entry of snapshot.workbook.formats(sheetId, {
      start: {row: body.topLeft.row, col: header.cell.col}, end: {row: body.bottomRight.row, col: header.cell.col},
    })) for (const target of ["bgColor", "textColor"] as const) add(target, normalizeWorksheetColor(concreteEffectiveFormat(entry)?.[target]), 1);
    const active = header.criterion;
    if (active?.type === "color") add(active.target, normalizeWorksheetColor(active.color), 0);
    return ownData({status: "available" as const, options: [...colors.values()]
      .sort((a, b) => a.target === b.target ? (a.color ?? "").localeCompare(b.color ?? "") : a.target === "bgColor" ? -1 : 1)
      .map(option => ({...option, filterEnabled: header.filterEnabled, sortEnabled: header.sortEnabled,
        selected: active?.type === "color" && active.target === option.target && normalizeWorksheetColor(active.color) === option.color,
        filterCommand: {...header.clearCommand, criterion: {type: "color" as const, target: option.target, ...(option.color === null ? {} : {color: option.color})}},
        sortCommand: (header.clearCommand.kind === "session.setTableColumnFilter"
          ? {kind: "session.sortTableColumnByColor", tableId: header.clearCommand.tableId, columnId: header.clearCommand.columnId, target: option.target, ...(option.color === null ? {} : {color: option.color})}
          : {...header.clearCommand, kind: "session.sortRangeColumn", key: {kind: "color", col: header.cell.col, target: option.target, ...(option.color === null ? {} : {color: option.color})}}) as WorkbookFilterCommand}))});
  } catch (error) {
    if (error instanceof CalculationLimitError) return Object.freeze({status: "calculationLimit" as const});
    throw error;
  }
}
