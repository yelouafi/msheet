import { ownData } from "@msheet/core/owned-data";
import { normalizeBounds } from "@msheet/core/bounds";
import { colToLetter } from "@msheet/core/cell-address";
import { CalculationLimitError } from "@msheet/workbook-runtime";
import type { WorkbookSessionSnapshot } from "./workbook-session";
import { resolveWorkbookReferenceInput } from "./workbook-reference-input";
import { detectWorkbookRangeHeaders } from "./workbook-header-detection";

const models = new WeakMap<WorkbookSessionSnapshot, ReturnType<typeof readCreateTable>>();
/** `hasHeaders` is the header guess for the initial range (cached per snapshot: menus and the dialog share it). */
export function getWorkbookCreateTableReadModel(snapshot: WorkbookSessionSnapshot) {
  let model = models.get(snapshot);
  if (!model) models.set(snapshot, model = readCreateTable(snapshot));
  return model;
}
function readCreateTable(snapshot: WorkbookSessionSnapshot) {
  const {activeCell, ranges} = snapshot.selection;
  let range = {start: activeCell, end: activeCell}, limitReached = false;
  if (ranges.length === 1) {
    const bounds = normalizeBounds(ranges[0]);
    range = {start: bounds.topLeft, end: bounds.bottomRight};
    if (range.start.row === range.end.row && range.start.col === range.end.col) {
      try {range = snapshot.workbook.currentRegion(snapshot.activeSheetId, activeCell) ?? range;}
      catch (error) {if (error instanceof CalculationLimitError) limitReached = true; else throw error;}
    }
  }
  const label = (cell: typeof activeCell) => `$${colToLetter(cell.col)}$${cell.row + 1}`;
  const start = label(range.start), end = label(range.end);
  return ownData({sheetId: snapshot.activeSheetId, range, initialRangeLabel: `=${start === end ? start : `${start}:${end}`}`,
    hasHeaders: limitReached || detectWorkbookRangeHeaders(snapshot.workbook, snapshot.activeSheetId, range), enabled: !snapshot.editing && !snapshot.workbook.sheet(snapshot.activeSheetId).protection && !limitReached, limitReached});
}

/**
 * Resolve the host's draft into a captured command; execution remains session-owned. With `sheetId` (a dialog's owner
 * sheet) the reference resolves there and must stay there: another sheet, typed or through a name, is `otherSheet`.
 */
export function prepareWorkbookTableCreation(snapshot: WorkbookSessionSnapshot, input: {readonly reference: string; readonly hasHeaders: boolean; readonly sheetId?: string}) {
  if (snapshot.editing) return ownData({ok: false as const, code: "editingUnavailable" as const});
  if (typeof input?.hasHeaders !== "boolean") return ownData({ok: false as const, code: "invalidTableHeaders" as const});
  const owner = input.sheetId;
  if (owner !== undefined && !snapshot.workbook.sheets.some(sheet => sheet.id === owner)) return ownData({ok: false as const, code: "unknownSheet" as const});
  const resolved = resolveWorkbookReferenceInput(snapshot.workbook, owner ?? snapshot.activeSheetId, input.reference);
  if (!resolved.ok) return ownData(resolved);
  if (resolved.whole) return ownData({ok: false as const, code: "wholeAxisUnsupported" as const});
  if (owner !== undefined && resolved.sheetId !== owner) return ownData({ok: false as const, code: "otherSheet" as const});
  if (snapshot.workbook.sheets.find(sheet => sheet.id === resolved.sheetId)?.visibility !== "visible")
    return ownData({ok: false as const, code: "unknownSheet" as const});
  if (snapshot.workbook.sheet(resolved.sheetId).protection) return ownData({ok: false as const, code: "worksheetProtected" as const});
  return ownData({ok: true as const, command: {kind: "table.create" as const, sheetId: resolved.sheetId,
    start: resolved.range.start, end: resolved.range.end, hasHeaders: input.hasHeaders}});
}

export interface WorkbookCreateTableCommand {
  readonly kind: "createTableFromReference";
  readonly reference: string;
  readonly hasHeaders: boolean;
}
export type WorkbookCreateTableResult = {readonly ok: true} | {readonly ok: false; readonly code: string};
