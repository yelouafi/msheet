import {normalizeBounds} from "@msheet/core/bounds";
import {getSpreadsheetTableDataBodyBounds} from "@msheet/core/tables";
import {
  getWorkbookTableFilterHeadersReadModel,
  type WorkbookTableFilterCommand,
} from "./workbook-table-filter";
import {
  getWorkbookRangeFilterHeadersReadModel,
  type WorkbookRangeFilterCommand,
} from "./workbook-range-filter";
import type {WorkbookSessionSnapshot} from "./workbook-session";

export type WorkbookFilterTarget = {readonly kind: "table"; readonly tableId: string; readonly columnId: string}
  | {readonly kind: "range"; readonly sheetId: string; readonly filterId: string; readonly col: number};
export type WorkbookFilterCommand = WorkbookTableFilterCommand | WorkbookRangeFilterCommand;

export function getWorkbookFilterHeadersReadModel(snapshot: WorkbookSessionSnapshot) {
  return [...getWorkbookTableFilterHeadersReadModel(snapshot), ...getWorkbookRangeFilterHeadersReadModel(snapshot)];
}

export function getWorkbookFilterSource(snapshot: WorkbookSessionSnapshot, target: WorkbookFilterTarget) {
  if (target.kind === "table") {
    const header = getWorkbookTableFilterHeadersReadModel(snapshot).find(item => item.tableId === target.tableId && item.columnId === target.columnId);
    if (!header) return null;
    const table = snapshot.workbook.tables[target.tableId];
    return {header, sheetId: table.sheetId, body: getSpreadsheetTableDataBodyBounds(table)};
  }
  const header = getWorkbookRangeFilterHeadersReadModel(snapshot).find(item => item.sheetId === target.sheetId && item.filterId === target.filterId && item.col === target.col);
  if (!header) return null;
  const filter = snapshot.workbook.sheet(target.sheetId).filters![target.filterId], bounds = normalizeBounds(filter.range);
  const topLeft = {...bounds.topLeft, row: bounds.topLeft.row + (filter.hasHeaders ? 1 : 0)};
  const bottomRight = {...bounds.bottomRight, row: bounds.bottomRight.row - (filter.hasTotals ? 1 : 0)};
  return {header, sheetId: target.sheetId, body: topLeft.row <= bottomRight.row ? {topLeft, bottomRight} : null};
}
