import { ownData } from "@msheet/core/owned-data";
import {
  CalculationLimitError,
  type WorkbookFindMatch,
  type WorkbookFindOptions,
} from "@msheet/workbook-runtime";
import type { WorkbookSessionSnapshot } from "./workbook-session";

export type WorkbookSessionFindOptions = Omit<WorkbookFindOptions, "sheetId" | "replaceableOnly">;
export type WorkbookFindFailure = {readonly ok: false; readonly code: "empty" | "noMatch" | "calculationLimit"};
export type WorkbookFindAllResult = {readonly ok: true; readonly matches: readonly WorkbookFindMatch[]} | WorkbookFindFailure;
export type WorkbookFindNextResult = {readonly ok: true; readonly match: WorkbookFindMatch} | WorkbookFindFailure;

export function findWorkbookSessionCells(snapshot: WorkbookSessionSnapshot, options: WorkbookSessionFindOptions): WorkbookFindAllResult {
  if (options.query === "") return ownData({ok: false, code: "empty"});
  try {
    return ownData({ok: true, matches: snapshot.workbook.findCells({...options, sheetId: snapshot.activeSheetId})});
  } catch (error) {
    if (error instanceof CalculationLimitError) return ownData({ok: false, code: "calculationLimit"});
    throw error;
  }
}

/** Search order follows worksheet order and then the requested axis. Hidden
 * worksheet results remain listable but cannot become navigation targets. */
export function findNextWorkbookSessionCell(snapshot: WorkbookSessionSnapshot, options: WorkbookSessionFindOptions): WorkbookFindNextResult {
  const result = findWorkbookSessionCells(snapshot, options);
  if (!result.ok) return result;
  const match = chooseNextWorkbookFindMatch(snapshot.workbook.sheets,
    {sheetId: snapshot.activeSheetId, ...snapshot.selection.activeCell}, options.searchBy, result.matches);
  return ownData(match ? {ok: true as const, match} : {ok: false as const, code: "noMatch" as const});
}

export function chooseNextWorkbookFindMatch(sheets: WorkbookSessionSnapshot["workbook"]["sheets"],
  start: Pick<WorkbookFindMatch, "sheetId" | "row" | "col">, searchBy: WorkbookSessionFindOptions["searchBy"], matches: readonly WorkbookFindMatch[]) {
  const indices = new Map(sheets.map((sheet, index) => [sheet.id, {index, visible: sheet.visibility === "visible"}]));
  const activeIndex = indices.get(start.sheetId)?.index;
  if (activeIndex === undefined) return undefined;
  let first: WorkbookFindMatch | undefined;
  for (const match of matches) {
    const sheet = indices.get(match.sheetId); if (!sheet?.visible) continue;
    first ??= match;
    const delta = sheet.index - activeIndex || (searchBy === "columns"
      ? match.col - start.col || match.row - start.row : match.row - start.row || match.col - start.col);
    if (delta > 0) return match;
  }
  return first;
}

export type WorkbookSessionReplaceOptions = Omit<import("@msheet/workbook-runtime").WorkbookReplacementOptions, "sheetId" | "replaceAllOccurrences">;
export type WorkbookReplaceAllResult = {readonly ok: true; readonly replacementCount: number} | {readonly ok: false; readonly code: string};

export type WorkbookReplaceResult = {readonly ok: true; readonly match: WorkbookFindMatch; readonly replacementCount: number} | {readonly ok: false; readonly code: string};

export type WorkbookReplaceAndFindResult = WorkbookReplaceResult & {readonly nextMatch?: WorkbookFindMatch};
