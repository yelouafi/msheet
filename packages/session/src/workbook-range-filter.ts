import {getWorkbookFilterPermissions} from "./workbook-filter-permissions";
import {ownData, type Immutable} from "@msheet/core/owned-data";
import {normalizeBounds} from "@msheet/core/bounds";
import type {WorksheetFilterCriterion, WorksheetFilterSort} from "@msheet/core/types";
import type {WorkbookCommand, WorkbookSnapshot, CommandRejection} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";

type RangeColumn = {readonly sheetId: string; readonly filterId: string; readonly col: number; readonly expectedRevision: number};
export type WorkbookRangeFilterCommand = RangeColumn & (
  | {readonly kind: "session.setRangeColumnFilter"; readonly criterion: Immutable<WorksheetFilterCriterion> | null}
  | {readonly kind: "session.sortRangeColumn"; readonly key: Immutable<WorksheetFilterSort>}
);

/** Range filters have no stable column identities. Never reuse coordinates
 * across a workbook publication, including removal/recreation of a region. */
export function prepareWorkbookRangeFilterCommand(workbook: WorkbookSnapshot, intent: Immutable<WorkbookRangeFilterCommand>):
  {readonly status: "prepared"; readonly command: WorkbookCommand} | CommandRejection {
  if (intent.expectedRevision !== workbook.revision)
    return {status: "rejected", code: "staleRevision", message: "The workbook changed. Reopen the filter menu."};
  const sheet = workbook.sheets.some(sheet => sheet.id === intent.sheetId) ? workbook.sheet(intent.sheetId) : undefined;
  const filter = sheet?.filters && Object.hasOwn(sheet.filters, intent.filterId) ? sheet.filters[intent.filterId] : undefined;
  const bounds = filter && normalizeBounds(filter.range);
  if (!filter || !bounds || !Number.isSafeInteger(intent.col) || intent.col < bounds.topLeft.col || intent.col > bounds.bottomRight.col)
    return {status: "rejected", code: "missingFilterColumn", message: "The filter column no longer exists."};
  if (intent.kind === "session.sortRangeColumn") return {status: "prepared", command: {
    kind: "range.sort", sheetId: intent.sheetId, hasHeaders: filter.hasHeaders,
    range: {start: bounds.topLeft, end: {...bounds.bottomRight, row: bounds.bottomRight.row - (filter.hasTotals ? 1 : 0)}},
    keys: [{...intent.key, col: intent.col}],
  }};
  const criteria = {...filter.criteria};
  if (intent.criterion === null) delete criteria[intent.col]; else criteria[intent.col] = intent.criterion;
  return {status: "prepared", command: {kind: "filter.set", target: {kind: "range", sheetId: intent.sheetId, filterId: intent.filterId},
    criteria: criteria as Readonly<Record<number, WorksheetFilterCriterion>>}};
}

export function getWorkbookRangeFilterHeadersReadModel(snapshot: WorkbookSessionSnapshot) {
  const sheetId = snapshot.activeSheetId, sheet = snapshot.workbook.sheet(sheetId);
  return ownData(Object.entries(sheet.filters ?? {}).flatMap(([filterId, filter]) => {
    if (!filter.hasHeaders) return [];
    const bounds = normalizeBounds(filter.range);
    const start = {...bounds.topLeft, row: bounds.topLeft.row + 1}, end = {...bounds.bottomRight, row: bounds.bottomRight.row - (filter.hasTotals ? 1 : 0)};
    const permissions = getWorkbookFilterPermissions(snapshot, sheetId, start.row <= end.row ? {start, end} : null);
    return Array.from({length: bounds.bottomRight.col - bounds.topLeft.col + 1}, (_, index) => {
      const col = bounds.topLeft.col + index;
      const target = {sheetId, filterId, col, expectedRevision: snapshot.workbook.revision};
      const value = snapshot.workbook.cell(sheetId, {row: bounds.topLeft.row, col})?.value;
      const label = value && typeof value === "object" ? value.kind === "number" ? String(value.value) : value.type : String(value ?? "");
      return {target: {kind: "range" as const, sheetId, filterId, col}, label, id: JSON.stringify([sheetId, filterId, col]), ...target, cell: {row: bounds.topLeft.row, col},
        ...permissions, criterion: filter.criteria[col] ?? null,
        filtered: !!filter.criteria[col], sort: filter.sort?.col === col ? filter.sort : null,
        clearCommand: {...target, kind: "session.setRangeColumnFilter" as const, criterion: null},
        sortOptions: (["asc", "desc"] as const).map(order => ({order,
          command: {...target, kind: "session.sortRangeColumn" as const, key: {kind: "value" as const, col, order}}}))};
    });
  }));
}
